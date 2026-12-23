/** Data of files in SQL, and the .mdx analyses: each of their queries computed and shown to the assistant as text. */
import { z } from "zod";
import { readFile } from "node:fs/promises";
import { checkMdx, columnsNamed, components, sameColumn, type QueryData } from "@shared/mdx";
import { inProject, resolvePath } from "@server/projects";
import { fileTables, selectOnly } from "@server/analysis/files";
import { queryData } from "@server/analysis/compute";
import { tool } from "../tool";

const cell = (v: unknown) => (v === null || v === undefined ? "" : typeof v === "number" && !Number.isInteger(v) ? String(Math.round(v * 1e6) / 1e6) : String(v).slice(0, 160).replace(/[|\n]/g, " "));
const table = (columns: string[], rows: unknown[][]) => [columns.join(" | "), ...rows.map((r) => r.map(cell).join(" | "))].join("\n");

export const queryFiles = tool({
  name: "query_files",
  description:
    "SQL (SQLite SELECT) on CSV and Excel files of the project, whatever their size: the first file is the table `data`, each is also named after its file (and sheet). Without `sql`: each table's columns, row count and first rows. Files are read as they are now; nothing is written.",
  args: z.object({ files: z.array(z.string()).min(1).max(8).describe("Paths; an Excel sheet: \"Budget.xlsx#Sheet 2\" (default: its first sheet)."), sql: z.string().optional(), rows: z.number().int().min(1).max(500).optional().describe("Rows shown (default 60).") }),
  async run(a, ctx) {
    const t = await fileTables(ctx.project, a.files);
    const shown = a.rows ?? (a.sql ? 60 : 5);
    const run = (sql: string) => {
      const q = t.db.query(sql);
      return { columns: q.columnNames, rows: q.values() as unknown[][] };
    };
    if (a.sql) {
      const r = run(selectOnly(a.sql));
      return `${r.rows.length} row(s)${r.rows.length > shown ? `, the first ${shown}` : ""}:\n${table(r.columns, r.rows.slice(0, shown))}`;
    }
    return t.tables.map((x) => `${x.name}${x === t.tables[0] ? " (also data)" : ""} — ${x.file}: ${x.rows} rows. Columns: ${x.columns.map((c, i) => `"${c}" ${x.types[i]}`).join(", ")}.\n${table(x.columns, run(`SELECT * FROM "${x.name.replace(/"/g, '""')}" LIMIT ${shown}`).rows)}`).join("\n\n");
  },
});

const dataText = (d: QueryData, rows: number) => `${d.name} — ${d.source}: ${d.rows.length} row(s)${d.truncated ? ` (cut at the app's limit)` : ""}, ${d.ms} ms\n${table(d.columns.map((c) => c.name), d.rows.slice(0, rows))}${d.rows.length > rows ? "\n…" : ""}${d.total ? `\nTotal: ${d.total.map(cell).join(" | ")}` : ""}`;

export const checkAnalysis = tool({
  name: "check_analysis",
  description: "Compute every query of an .mdx analysis (or those named) as the user sees them: first rows, totals, errors, and components naming a column their query does not have. Always call it after writing an analysis, and read the figures before commenting on them.",
  args: z.object({ path: z.string(), queries: z.array(z.string()).optional(), rows: z.number().int().min(1).max(200).optional().describe("Rows shown per query (default 12).") }),
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    const { nodes, queries, errors } = checkMdx((await readFile(resolvePath(ctx.project, path), "utf8")).replace(/^\uFEFF/, ""));
    const wanted = a.queries?.length ? queries.filter((q) => a.queries!.includes(q.name)) : queries;
    ctx.status("Computing the queries…");
    const out = await Promise.all(wanted.map(async (q) => {
      try {
        const d = await queryData(ctx.project, q, true);
        for (const n of components(nodes)) {
          if (n.props.query !== q.name) continue;
          const missing = columnsNamed(n).filter((c) => !d.columns.some((x) => sameColumn(x.name, c)));
          if (missing.length) errors.push(`line ${n.line}: <${n.name}> names ${missing.map((m) => `"${m}"`).join(", ")}, not a column of ${q.name} (${d.columns.map((c) => c.name).join(", ")})`);
        }
        return dataText(d, a.rows ?? 12);
      } catch (e) {
        errors.push(`query ${q.name}: ${e instanceof Error ? e.message : e}`);
        return "";
      }
    }));
    return [errors.length ? `Errors to fix:\n${errors.map((e) => `- ${e}`).join("\n")}` : "No error.", ...out.filter(Boolean)].join("\n\n");
  },
});
