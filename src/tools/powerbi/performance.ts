/**
 * Performance: a query's server timings as DAX Studio gives them (formula engine, storage engine, cold and warm), DAX
 * Studio's other commands (model size, exports), and how long a report page and each of its visuals take to open.
 */
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { z } from "zod";
import { row } from "@server/db";
import { reportRef } from "@server/library/reports";
import { timeReport, type Opening } from "@server/capture/performance";
import { timeDax } from "@server/pbi/dax";
import { benchmark, dscmd, dscmdPath, inTemp, INSTALL, sizesOf, type Target, type Timing } from "@server/pbi/dscmd";
import { inProject, resolvePath } from "@server/projects";
import { datasetOf, reportOf } from "../db/items";
import { changing } from "../files/common";
import { tool, type ToolContext } from "../tool";
import { reportFor, which } from "./screenshot";
import { visualQuery } from "./visual-data";

const model = { dataset_id: z.number().int().optional().describe("dataset.id"), desktop: z.string().optional().describe("Or a report open now in Power BI Desktop: its file name, \"Sales.pbix\" or \"Sales.pbip\".") };
const targetOf = (ctx: ToolContext, a: { dataset_id?: number; desktop?: string }): { target: Target; name: string } => {
  if (a.desktop) return { target: { desktop: a.desktop.split(/[\\/]/).pop()! }, name: a.desktop };
  const d = datasetOf(ctx, a.dataset_id);
  return { target: { ref: d.ref }, name: `model ${d.id} "${d.name}"` };
};

const mean = (l: number[]) => (l.length ? l.reduce((s, n) => s + n, 0) / l.length : 0);
const ms = (n: number) => `${Math.round(n).toLocaleString("en")} ms`;
const spread = (l: number[]) => (l.length > 1 ? `${ms(mean(l))} (${ms(Math.min(...l))} – ${ms(Math.max(...l))})` : ms(mean(l)));

/** The runs of a query as text: the averages by cache, and where the time goes. */
export function timingText(runs: Timing[], traced: boolean) {
  const lines = (["Cold", "Warm"] as const).flatMap((cache) => {
    const l = runs.filter((r) => r.cache === cache);
    if (!l.length) return [];
    const avg = (k: "fe" | "se" | "seQueries" | "seCpu" | "seCache") => mean(l.map((r) => r[k]));
    const total = mean(l.map((r) => r.total));
    if (!traced) return [`${cache} (${l.length} runs): ${spread(l.map((r) => r.total))}, ${l[0].rows} rows`];
    return [`${cache} (${l.length} runs): total ${spread(l.map((r) => r.total))} | FE ${ms(avg("fe"))} (${total ? Math.round((100 * avg("fe")) / total) : 0} %) | SE ${ms(avg("se"))} (${total ? Math.round((100 * avg("se")) / total) : 0} %) | SE queries ${avg("seQueries").toFixed(0)}, from its cache ${avg("seCache").toFixed(0)} | SE CPU ${ms(avg("seCpu"))}${avg("se") ? ` (parallelism ×${(avg("seCpu") / avg("se")).toFixed(1)})` : ""} | ${l[0].rows} rows`];
  });
  return `${lines.join("\n")}${traced ? "" : "\nOnly the whole time could be measured: the trace of the engines needs a contributor of the workspace (or the model open in Power BI Desktop)."}`;
}

export const daxPerformance = tool({
  name: "dax_performance",
  description:
    "How fast a DAX query is, in detail, as DAX Studio's server timings: total, formula engine (FE), storage engine (SE), SE queries, CPU and cache, cold (cache emptied) and warm, averaged over several runs. Give several queries to compare versions of a measure (DEFINE MEASURE … EVALUATE …), or a visual of a library report (its query made from its fields and filters). A high FE share: iterators, context transitions, many small SE queries; a high SE share: big scans, high-cardinality columns, complex relationships. A cold run empties the model's cache for everyone: few of them on a model in use. Without DAX Studio on the computer: whole times only.",
  args: z.object({
    ...model,
    queries: z.array(z.object({ name: z.string().optional(), query: z.string() })).max(5).optional().describe("Whole DAX queries (EVALUATE …), measured in turn."),
    report_id: z.number().int().optional().describe("With visual: a library report."), visual: z.string().optional().describe("visual.name, or its title."),
    cold: z.number().int().min(0).max(10).optional().describe("Default 2."), warm: z.number().int().min(0).max(20).optional().describe("Default 3."),
    role: z.string().optional().describe("Measured as a security role (RLS)."), user: z.string().optional().describe("Measured as this person (RLS): their address."),
  }),
  async run(a, ctx) {
    const queries = [...(a.queries ?? [])];
    let dataset = a.dataset_id;
    if (a.visual) {
      if (!a.report_id) throw new Error("Give report_id with visual.");
      const r = reportOf(ctx, a.report_id);
      const v = row<{ id: number; name: string; title: string | null }>("SELECT id, name, title FROM visual WHERE report_id = ? AND (name = ? OR title = ?) ORDER BY id LIMIT 1", r.id, a.visual, a.visual);
      if (!v) throw new Error(`No visual "${a.visual}" in report ${r.id}.`);
      if (!r.dataset_id && !a.desktop) throw new Error(`Report ${r.id} has no semantic model in the library.`);
      dataset ??= r.dataset_id ?? undefined;
      const { query, skipped } = visualQuery(r.id, v.id, [], 1000);
      queries.push({ name: `Visual "${v.title ?? v.name}"${skipped ? ` (${skipped} filter(s) left out)` : ""}`, query });
    }
    if (!queries.length) throw new Error("Give queries, or report_id and visual.");
    const { target, name } = targetOf(ctx, { dataset_id: dataset, desktop: a.desktop });
    const cold = a.cold ?? 2, warm = a.warm ?? 3;
    if (!cold && !warm) throw new Error("Ask for at least one run (cold or warm).");
    const studio = !!dscmdPath();
    if (!studio && "desktop" in target) throw new Error(INSTALL);
    if (!studio && (a.role || a.user)) throw new Error(`Measuring as a role or a person needs DAX Studio. ${INSTALL}`);
    const out = [`On ${name}:`];
    for (const [i, q] of queries.entries()) {
      ctx.status(`Measuring ${q.name ?? `query ${i + 1}`}…`);
      let text: string;
      if (studio) {
        const r = await benchmark(target, q.query, { cold, warm, role: a.role, user: a.user, signal: ctx.signal });
        text = timingText(r.runs, r.traced);
      } else {
        const r = await timeDax((target as { ref: Parameters<typeof timeDax>[0] }).ref, q.query, Math.max(2, cold + warm));
        text = `First run ${ms(r.runs[0].ms)}, then ${spread(r.runs.slice(1).map((x) => x.ms))}; ${ms(r.empty)} of it is the network and the service (an empty query). ${r.runs[0].rows} rows.`;
      }
      out.push(`${q.name ?? `Query ${i + 1}`}\n${text}${a.visual ? `\nQuery: ${q.query}` : ""}`);
    }
    if (!studio) out.push(`Whole times only (no FE / SE, the cache not emptied). ${INSTALL}`);
    return out.join("\n\n");
  },
});

const mb = (n: number) => (n >= 1e6 ? `${(n / 1e6).toFixed(1)} MB` : `${Math.round(n / 1e3)} kB`);

export const daxStudio = tool({
  name: "dax_studio",
  description:
    "DAX Studio's other functions (it must be on the computer). model_size: what weighs in a model — its tables and columns with size, cardinality, encoding, unused ones, rows without a match — and the .vpax file (VertiPaq Analyzer). export_query: a query's whole result in a file, without the app's row limit (.csv, .json, .txt, .parquet, .xlsx). export_tables: whole tables, one CSV each. For a query's times: dax_performance.",
  args: z.object({
    action: z.enum(["model_size", "export_query", "export_tables"]),
    ...model,
    path: z.string().optional().describe("The file made in the project (export_tables: a folder)."),
    query: z.string().optional().describe("export_query."), tables: z.array(z.string()).optional().describe("export_tables: their names."),
    statistics: z.boolean().optional().describe("model_size: also count the real values of the columns (heavier on the model)."),
    top: z.number().int().min(5).max(200).optional().describe("model_size: columns shown (default 30)."),
  }),
  changes: true,
  async run(a, ctx) {
    const { target, name } = targetOf(ctx, a);
    const path = inProject(ctx.project, a.path ?? (a.action === "model_size" ? "output/model.vpax" : a.action === "export_query" ? "output/query.csv" : "output/tables"));
    const abs = resolvePath(ctx.project, path);
    // A list separated by commas: those of a name are doubled.
    const escaped = (t: string) => t.replace(/([\\,])/g, "$1$1");
    let command: (dir: string) => string[];
    if (a.action === "model_size") {
      if (!/\.vpax$/i.test(path)) throw new Error("path: a .vpax file.");
      command = () => ["vpax", abs, ...(a.statistics ? [] : ["-r"])];
    } else if (a.action === "export_query") {
      if (!a.query) throw new Error("Give query.");
      if (!/\.(csv|json|txt|parquet|xlsx)$/i.test(path)) throw new Error("path: a .csv, .json, .txt, .parquet or .xlsx file.");
      command = (dir) => [/\.xlsx$/i.test(path) ? "xlsx" : "file", abs, "-f", join(dir, "query.dax")];
    } else {
      if (!a.tables?.length) throw new Error("Give tables (whole tables are heavy: only those needed).");
      const tables = a.tables.map(escaped).join(",");
      command = () => ["export", "csv", abs, "-t", tables];
    }
    ctx.status("DAX Studio is working…");
    const { changed } = await changing(ctx, `DAX Studio: ${a.action} ${path}`, [path], async () => {
      await mkdir(a.action === "export_tables" ? abs : dirname(abs), { recursive: true });
      await inTemp(async (dir) => {
        // A query goes in a file: quotes and line breaks do not survive a command line everywhere.
        if (a.query) await writeFile(join(dir, "query.dax"), a.query);
        await dscmd(command(dir), target, { seconds: 600, signal: ctx.signal });
      });
    });
    if (a.action !== "model_size") return `Exported from ${name}: ${changed.join(", ") || `${path} (as it already was)`}.`;
    const s = await sizesOf(new Uint8Array(await readFile(abs)));
    const total = s.tables.reduce((n, t) => n + t.size, 0) || 1;
    const share = (n: number) => `${((100 * n) / total).toFixed(1)} %`;
    const unused = s.columns.filter((c) => !c.used);
    return [
      `${name}: ${mb(total)}, ${s.tables.length} tables, ${s.columns.length} columns (${path}, opens in DAX Studio).`,
      `Tables (size | share | rows | rows without a match):\n${s.tables.slice(0, 25).map((t) => `${t.name} | ${mb(t.size)} | ${share(t.size)} | ${t.rows.toLocaleString("en")} | ${t.violations}`).join("\n")}`,
      `Columns (size | share | distinct values | dictionary | encoding | type):\n${s.columns.slice(0, a.top ?? 30).map((c) => `'${c.table}'[${c.name}] | ${mb(c.size)} | ${share(c.size)} | ${c.cardinality.toLocaleString("en")} | ${mb(c.dictionary)} | ${c.encoding} | ${c.type}`).join("\n")}`,
      unused.length && `Used by nothing in the model (reports may still use them) — ${mb(unused.reduce((n, c) => n + c.size, 0))}: ${unused.slice(0, 40).map((c) => `'${c.table}'[${c.name}]`).join(", ")}${unused.length > 40 ? ` (+${unused.length - 40})` : ""}`,
    ].filter(Boolean).join("\n\n");
  },
});

/** Openings of a page as text: the whole page, then its visuals, the slowest first. */
export function openingText(runs: Opening[]) {
  const [first, ...next] = runs;
  const later = next.length ? next : runs;
  const seconds = (n: number) => `${(n / 1000).toFixed(2)} s`;
  const avg = (f: (o: Opening) => number | undefined) => { const l = later.map(f).filter((n): n is number => n !== undefined); return l.length ? mean(l) : undefined; };
  const show = (n: number | undefined) => (n === undefined ? "–" : seconds(n));
  const visuals = first.visuals.map((v) => {
    const of = (o: Opening) => o.visuals.find((x) => x.name === v.name);
    return { ...v, first: v.at, at: avg((o) => of(o)?.at), wait: avg((o) => of(o)?.wait), dax: avg((o) => of(o)?.dax) };
  }).sort((a, b) => (b.at ?? Infinity) - (a.at ?? Infinity));
  const never = visuals.filter((v) => v.first === undefined || v.at === undefined);
  const errors = [...new Set(runs.flatMap((r) => r.errors))];
  return [
    `Page "${first.page.displayName}" (${first.page.name}): ${seconds(first.rendered)} the first time (a browser that has never opened Power BI)${next.length ? `, then ${later.map((r) => seconds(r.rendered)).join(", ")}` : ""}. The report itself is there after ${show(avg((r) => r.loaded))}; ${first.visuals.length} visuals with data, ${first.queries.length} queries.`,
    `Visuals, the last drawn first (drawn after | first time | its queries: number, waited, of which DAX on the model):\n${visuals.map((v) => `${v.type} "${v.title ?? ""}" (${v.name}) | ${show(v.at)} | ${show(v.first)} | ${v.queries ? `${v.queries}, ${show(v.wait)}, ${show(v.dax)}` : "none seen"}`).join("\n")}`,
    never.length && `NOT DRAWN within 60 s: ${never.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ")}.`,
    errors.length && `Errors: ${errors.join(" | ")}`,
    "Times are counted from the opening of the page, on this computer's network. Queries all start together: a visual drawn late with a short DAX time waited for the others or takes long to draw. For the detail of a slow one: dax_performance with its report_id and visual.",
  ].filter(Boolean).join("\n\n");
}

export const visualPerformance = tool({
  name: "visual_performance",
  description: "How many seconds a report page takes to open and each of its visuals to be drawn, as Power BI Desktop's Performance analyzer: the page is opened several times in a real browser (the first with nothing in cache), with each visual's queries, the wait and the DAX time on the model. To find what is slow, compare two pages, or check an improvement.",
  args: z.object({ ...which, page: z.string().optional().describe("Name or display name (default: the page the report opens on)."), runs: z.number().int().min(1).max(6).optional().describe("Openings (default 3).") }),
  async run(a, ctx) {
    const { r, trainer } = await reportFor(ctx, a);
    const asked = a.page ?? trainer?.page;
    // The embed only knows a page by its name.
    const name = asked ? (row<{ name: string }>("SELECT name FROM page WHERE report_id = ? AND (name = ? OR lower(display_name) = lower(?)) LIMIT 1", r.id, asked, asked)?.name ?? asked) : undefined;
    const runs = await timeReport(reportRef(r), { page: name, runs: a.runs ?? 3, signal: ctx.signal, onRun: (n) => ctx.status(`Opening the page, ${n} of ${a.runs ?? 3}…`) });
    if (name && runs[0].page.name !== name) throw new Error(`No page "${a.page}" in this report (it opened "${runs[0].page.displayName}"): SELECT name, display_name FROM page WHERE report_id = ${r.id}.`);
    return `Report "${r.name}"\n${openingText(runs)}`;
  },
});
