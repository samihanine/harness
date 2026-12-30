/** The audience of a report: its views (Power BI's usage metrics) and who has access to it. */
import { z } from "zod";
import { row } from "@server/db";
import { accessOf, usageModel, usageQueries, usageRows, usageSchema, type Part } from "@server/pbi/audience";
import { rowsText } from "@server/pbi/dax";
import { reportOf } from "../db/items";
import { tool } from "../tool";

const TITLES: Record<Part, string> = { total: "In all", days: "By day", users: "By person", pages: "By page", how: "By way of access", opening: "Time to open (as Power BI records it; P50: the typical one)", reports: "Every report of the workspace" };
const PARTS = Object.keys(TITLES) as [Part, ...Part[]];

export const reportAudience = tool({
  name: "report_audience",
  description:
    "The audience of a library report, from Power BI's usage metrics (last 30 days, today excluded, refreshed once a day): views and viewers in all (total), by day (days), by person (users), by page (pages), by way of access — app, workspace, web, mobile (how), the times it took people to open it (opening), and every report of its workspace compared (reports). access: who has access to it. `query`: your own DAX on the usage model, when these do not answer (query: \"schema\" lists its tables, columns and measures). Needs a contributor of the workspace.",
  args: z.object({
    report_id: z.number().int().describe("report.id"),
    show: z.array(z.enum(PARTS)).optional().describe("Default: total, days, users, pages."),
    days: z.number().int().min(1).max(30).optional().describe("The last days (default 30)."),
    access: z.boolean().optional().describe("Who has access: the workspace's members and roles, and the shares the user may read."),
    query: z.string().optional(),
  }),
  async run(a, ctx) {
    const r = reportOf(ctx, a.report_id);
    const model = r.dataset_id ? row<{ pbi_id: string; workspace_id: string | null }>("SELECT pbi_id, workspace_id FROM dataset WHERE id = ?", r.dataset_id) : undefined;
    if (!r.workspace_id) throw new Error(`Report ${r.id} was added from an app or My workspace: its workspace is not known, and the usage metrics are the workspace's. Add the report by its link in its workspace.`);
    const out: string[] = [`Report ${r.id} "${r.name}"`];
    if (a.access) {
      const { list, notes } = await accessOf(r.workspace_id, r.pbi_id ?? undefined, model?.workspace_id === r.workspace_id ? model.pbi_id : undefined);
      out.push(`Who has access (${list.length} entries; a group counts for one, and an app's own audiences are not given by Power BI):\n${list.map((u) => `${u.from} | ${u.type} | ${u.name} | ${u.id} | ${u.right}`).join("\n") || "(none read)"}${notes.length ? `\n${notes.join("\n")}` : ""}`);
      if (!a.show && !a.query) return out.join("\n\n");
    }
    ctx.status("Reading the usage metrics…");
    const usage = await usageModel(r.workspace_id);
    if (a.query && a.query.trim().toLowerCase() !== "schema") return [...out, rowsText(await usageRows(usage, a.query, ctx.signal), 200)].join("\n\n");
    const schema = await usageSchema(usage, ctx.signal);
    const tables = [...new Set(schema.columns.map((c) => c.table))];
    const about = `The usage model — tables: ${tables.map((t) => `'${t}'(${schema.columns.filter((c) => c.table === t).map((c) => c.name).join(", ")})`).join("; ")}. Measures: ${schema.measures.map((m) => `[${m}]`).join(", ") || "(not readable)"}. This report's id: ${r.pbi_id}.`;
    if (a.query) return [...out, about].join("\n\n");
    const days = a.days ?? 30;
    const { queries, missing } = usageQueries(schema, { report: r.pbi_id!, days, parts: a.show ?? ["total", "days", "users", "pages"] });
    out.push(`The last ${days} days:`);
    let failed = missing.length > 0;
    // One after the other: a small shared model.
    for (const q of queries) {
      const text = await usageRows(usage, q.query, ctx.signal).then((x) => rowsText(x, 200), (e) => ((failed = true), `(not read: ${e instanceof Error ? e.message : e})\nQuery: ${q.query}`));
      out.push(`${TITLES[q.part]}:\n${text}`);
    }
    if (missing.length) out.push(`Not found in this workspace's usage model: ${missing.join(", ")}.`);
    if (failed) out.push(`${about} Answer what is missing with \`query\`.`);
    return out.join("\n\n");
  },
});
