/** What a trainer file shows on the user's screen: read, and changed (page, slicers, filters); links to report views. */
import { z } from "zod";
import { reportUrl, withFilters } from "@shared/links";
import { kindOf } from "@shared/files";
import type { ReportView } from "@shared/trainer";
import { row } from "@server/db";
import { inProject } from "@server/projects";
import { changeView, readTrainer, splitField, trainerReport } from "@server/trainer/view";
import { reportOf } from "../db/items";
import { changing } from "../files/common";
import { showFile, viewerOf } from "../files/viewer";
import { tool, type ToolContext } from "../tool";

const viewText = (v: ReportView, reportId: number) => {
  const page = row<{ display_name: string | null }>("SELECT display_name FROM page WHERE report_id = ? AND name = ?", reportId, v.page_name)?.display_name;
  const f = (x: { table: string; column: string; operator: string; values: unknown[] }) => `'${x.table}'[${x.column}] ${x.values.length ? `${x.operator} ${JSON.stringify(x.values).slice(0, 600)}` : "(all)"}`;
  return [
    `Page ${v.page_name}${page ? ` "${page}"` : ""}.`,
    `Slicers of the page: ${v.slicers.map((s) => `${s.visual_name}${s.title ? ` "${s.title}"` : ""}: ${f(s)}`).join("; ") || "none"}.`,
    `Page filters: ${v.page.map(f).join("; ") || "none"}. Report filters: ${v.report.map(f).join("; ") || "none"}.`,
  ].join("\n");
};

const trainer = (ctx: ToolContext, path: string) => {
  const p = inProject(ctx.project, path);
  if (kindOf(p) !== "trainer") throw new Error(`${p} is not a -trainer.json file (create_document type trainer makes one from a library report).`);
  return p;
};
/** The file's report on the user's screen: its tab opened when it is not. */
function onScreen(ctx: ToolContext, path: string) {
  if (!viewerOf(ctx).tabs.some((t) => t.path === path)) showFile(ctx, path);
  return (action: string, args?: Record<string, unknown>) => ctx.browser(action, { ...args, file: path });
}

export const getReportView = tool({
  name: "get_report_view",
  description: "What a trainer file shows now on the user's screen: the page, its slicers with their selection, the page and report filters. (The report's pages, visuals and fields: SQL on page, visual, visual_field.)",
  args: z.object({ report: z.string().describe("The -trainer.json file.") }),
  async run(a, ctx) {
    const path = trainer(ctx, a.report);
    const f = await readTrainer(ctx.project, path);
    const r = await trainerReport(f);
    return `Report ${r.id} "${r.name}" (model: dataset ${r.dataset_id ?? "?"}).\n${viewText((await onScreen(ctx, path)("report.view")) as ReportView, r.id)}`;
  },
});

const values = z.array(z.any()).describe('Exact values ["France","Italy"]; [] clears; a date range with operator between: ["2026-01-01","2026-03-31"]; a hierarchy slicer: paths [[2026,"January"]] or a date range.');
export const setReportView = tool({
  name: "set_report_view",
  description:
    "Change what a trainer file shows on the user's screen: another page (then its slicers), selections in slicers, page or report filters. Prefer the page's slicer on the column to a filter (a filter on a column a slicer already filters empties the visuals). Values are checked against the model. Returns what the screen shows.",
  args: z.object({
    report: z.string().describe("The -trainer.json file."),
    page: z.string().optional().describe("Page name or display name."),
    slicers: z.array(z.object({ slicer: z.string().describe("Its visual name, title, or column 'Table'[Column]."), operator: z.enum(["in", "between", ">=", "<="]).optional(), values })).max(12).optional(),
    filters: z.array(z.object({ field: z.string().describe("'Table'[Column]"), operator: z.enum(["in", "not in", "=", "<>", ">", ">=", "<", "<=", "between", "contains"]).optional(), values, scope: z.enum(["page", "report"]).optional() })).max(12).optional(),
    reset: z.boolean().optional().describe("Start from the report as published."),
  }),
  changes: true,
  async run(a, ctx) {
    const path = trainer(ctx, a.report);
    const r = await trainerReport(await readTrainer(ctx.project, path));
    const page = a.page ? (row<{ name: string }>("SELECT name FROM page WHERE report_id = ? AND (name = ?2 OR lower(display_name) = lower(?2))".replace("report_id = ?", "report_id = ?1"), r.id, a.page)?.name ?? a.page) : undefined;
    const { value } = await changing(ctx, `Change the view of ${path}`, [path], () => changeView(ctx.project, path, { page, slicers: a.slicers as never, filters: a.filters as never, reset: a.reset }, onScreen(ctx, path), ctx.status));
    return `${value.notes.length ? `${value.notes.join(" ")}\n` : ""}The screen shows:\n${viewText(value.view, r.id)}`;
  },
});

export const reportLink = tool({
  name: "report_link",
  description: "The Power BI link of a library report's page (or one visual), with filters in it: for a presentation's slides (a line of its own, or @view x,y,w,h <link>) and to send to someone.",
  args: z.object({ report_id: z.number().int(), page: z.string().optional().describe("page.name or display name (default: the first)."), visual: z.string().optional().describe("visual.name or title."), filters: z.array(z.object({ field: z.string().describe("'Table'[Column]"), operator: z.string().default("in"), values: z.array(z.any()) })).optional() }),
  async run(a, ctx) {
    const r = reportOf(ctx, a.report_id);
    const page = row<{ id: number; name: string }>(`SELECT id, name FROM page WHERE report_id = ?1 ${a.page ? "AND (name = ?2 OR lower(display_name) = lower(?2))" : ""} ORDER BY position LIMIT 1`, ...(a.page ? [r.id, a.page] : [r.id]));
    if (!page) throw new Error(a.page ? `No page "${a.page}" in report ${r.id}.` : `Report ${r.id} has no page read.`);
    const visual = a.visual ? row<{ name: string }>("SELECT name FROM visual WHERE page_id = ?1 AND (name = ?2 OR lower(title) = lower(?2)) LIMIT 1", page.id, a.visual)?.name : undefined;
    if (a.visual && !visual) throw new Error(`No visual "${a.visual}" on this page.`);
    return withFilters(`${reportUrl(r.ref)}/${page.name}${visual ? `/${visual}` : ""}`, (a.filters ?? []).map((f) => ({ ...splitField(f.field), operator: f.operator, values: f.values as unknown[] })));
  },
});
