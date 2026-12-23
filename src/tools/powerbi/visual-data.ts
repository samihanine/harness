/**
 * The data a visual shows, as it summarizes it. A trainer file open next to the chat: the visual on screen exports its
 * data (with the user's filters); when Power BI refuses (tenant setting, visual type), or for a library report, the same
 * figures are queried with DAX from the visual's rows: its fields, the report / page / visual filters, the report
 * measures, and the trainer file's slicers and filters.
 */
import { z } from "zod";
import { row, rows } from "@server/db";
import { dax, rowsText } from "@server/pbi/dax";
import { datasetOf, reportOf } from "../db/items";
import { inProject } from "@server/projects";
import { readTrainer, trainerReport } from "@server/trainer/view";
import { viewerOf } from "../files/viewer";
import { tool } from "../tool";

type FieldRow = { role: string; field: string; active: number | null };
type FilterRow = { field: string; operator: string; values: string | null };

const lit = (v: unknown) => (typeof v === "number" || typeof v === "boolean" ? String(v).toUpperCase() : /^\d{4}-\d{2}-\d{2}/.test(String(v)) ? `DATEVALUE("${String(v).slice(0, 10)}")` : `"${String(v).replace(/"/g, '""')}"`);
const AGG: Record<string, string> = { sum: "SUM", avg: "AVERAGE", average: "AVERAGE", count: "COUNTA", countnonnull: "COUNTA", min: "MIN", max: "MAX", distinctcount: "DISTINCTCOUNT" };
const COLUMN = /^'([^']|'')+'\[[^\]]+\]$|^[A-Za-z_]\w*\[[^\]]+\]$/;

/** A DAX filter table for a filter row; undefined when it cannot be said in DAX. */
function filterTable(f: FilterRow) {
  if (!COLUMN.test(f.field)) return undefined;
  const values = (() => { try { return JSON.parse(f.values ?? "[]") as unknown[]; } catch { return []; } })();
  const c = f.field;
  const cond: Record<string, string> = { "=": "=", "<>": "<>", ">": ">", ">=": ">=", "<": "<", "<=": "<=" };
  if (f.operator === "in" && values.length) return `TREATAS({${values.map(lit).join(", ")}}, ${c})`;
  if (f.operator === "not in" && values.length) return `FILTER(ALL(${c}), NOT ${c} IN {${values.map(lit).join(", ")}})`;
  if (cond[f.operator]) return `FILTER(ALL(${c}), ${c} ${cond[f.operator]} ${lit(values[0])})`;
  if (f.operator === "between") return `FILTER(ALL(${c}), ${c} >= ${lit(values[0])} && ${c} <= ${lit(values[1])})`;
  if (f.operator === "contains") return `FILTER(ALL(${c}), CONTAINSSTRING(${c}, ${lit(values[0])}))`;
  if (f.operator === "starts with") return `FILTER(ALL(${c}), LEFT(${c}, ${String(values[0]).length}) = ${lit(values[0])})`;
  if (f.operator === "is blank") return `FILTER(ALL(${c}), ISBLANK(${c}))`;
  if (f.operator === "is not blank") return `FILTER(ALL(${c}), NOT ISBLANK(${c}))`;
  return undefined;
}

/** The DAX query of a visual from its rows (and the filters acting on it). */
export function visualQuery(reportId: number, visualId: number, extra: FilterRow[], top: number) {
  const v = row<{ page_id: number }>("SELECT page_id FROM visual WHERE id = ?", visualId)!;
  const fields = rows<FieldRow>("SELECT role, field, active FROM visual_field WHERE visual_id = ? ORDER BY role, position", visualId).filter((f) => f.active !== 0);
  const measures = rows<{ table_name: string; name: string; expression: string }>("SELECT table_name, name, expression FROM report_measure WHERE report_id = ?", reportId);
  const filters = [...rows<FilterRow>("SELECT field, operator, \"values\" FROM filter WHERE report_id = ? AND ((page_id IS NULL AND visual_id IS NULL) OR (page_id = ? AND visual_id IS NULL) OR visual_id = ?)", reportId, v.page_id, visualId), ...extra];
  const groups: string[] = [];
  const values: string[] = [];
  // A measure is often written 'Table'[Measure], like a column: told apart by the model's and the report's measures.
  const datasetId = row<{ dataset_id: number | null }>("SELECT dataset_id FROM report WHERE id = ?", reportId)?.dataset_id;
  const measureNames = new Set([...measures.map((m) => m.name), ...(datasetId ? rows<{ name: string }>("SELECT name FROM measure WHERE dataset_id = ?", datasetId).map((m) => m.name) : [])].map((n) => n.toLowerCase()));
  const nameOf = (field: string) => field.match(/\[([^\]]+)\]$/)?.[1] ?? "";
  fields.forEach((f, i) => {
    const agg = f.field.match(/^(\w+)\((.+)\)$/);
    if (agg) values.push(`"${f.field.replace(/"/g, "'")}", ${AGG[agg[1].toLowerCase()] ?? "SUM"}(${agg[2]})`);
    else if (/^\[[^\]]+\]$/.test(f.field)) values.push(`"${f.field.slice(1, -1).replace(/"/g, "'")}", ${f.field}`);
    else if (COLUMN.test(f.field) && measureNames.has(nameOf(f.field).toLowerCase())) values.push(`"${nameOf(f.field).replace(/"/g, "'")}", [${nameOf(f.field)}]`);
    else if (COLUMN.test(f.field) && !groups.includes(f.field)) groups.push(f.field);
    void i;
  });
  if (!groups.length && !values.length) throw new Error("This visual has no field to query.");
  const tables = filters.map(filterTable);
  const skipped = tables.filter((t) => !t).length;
  const used = measures.filter((m) => fields.some((f) => f.field.includes(`[${m.name}]`)));
  const define = used.length ? `DEFINE\n${used.map((m) => `MEASURE '${m.table_name.replace(/'/g, "''")}'[${m.name}] = ${m.expression}`).join("\n")}\n` : "";
  return { query: `${define}EVALUATE TOPN(${top}, SUMMARIZECOLUMNS(${[...groups, ...tables.filter(Boolean), ...new Set(values)].join(", ")}))`, skipped };
}

export const getVisualData = tool({
  name: "get_visual_data",
  description: "The data a visual shows (its summarized rows, as text): of a trainer file open next to the chat, with the user's slicers and filters; or of a library report. Use it to read exact figures of a visual.",
  args: z.object({
    report: z.string().optional().describe("A -trainer.json file of the project."),
    report_id: z.number().int().optional().describe("Or a report of the library (report.id)."),
    visual: z.string().describe("visual.name, or its title."),
    rows: z.number().int().min(1).max(500).optional().describe("Default 50."),
  }),
  async run(a, ctx) {
    const top = a.rows ?? 50;
    const path = a.report ? inProject(ctx.project, a.report) : undefined;
    const file = path ? await readTrainer(ctx.project, path) : undefined;
    if (!file && !a.report_id) throw new Error("Give report (a trainer file) or report_id.");
    const r = reportOf(ctx, file ? (await trainerReport(file)).id : a.report_id!);
    const v = row<{ id: number; name: string; title: string | null }>("SELECT id, name, title FROM visual WHERE report_id = ? AND (name = ? OR title = ?) ORDER BY id LIMIT 1", r.id, a.visual, a.visual);
    let why = "";
    if (path && viewerOf(ctx).tabs.some((t) => t.path === path)) {
      try {
        const out = (await ctx.browser("report.visualData", { file: path, visual: v?.name ?? a.visual, rows: top })) as { title?: string; csv: string };
        return `Visual "${out.title ?? a.visual}" (as exported from the screen):\n${out.csv.trim() || "(no data)"}`;
      } catch (e) {
        why = e instanceof Error ? e.message : String(e);
      }
    }
    if (!v) throw new Error(`No visual "${a.visual}" in report ${r.id}${why ? ` (and the screen refused: ${why})` : ""}.`);
    if (!r.dataset_id) throw new Error(`Report ${r.id} has no semantic model in the library: its data cannot be queried.`);
    const view = [...(file?.slicers ?? []), ...(file?.filters ?? [])].filter((f) => f.values.length && !Array.isArray(f.values[0])).map((f): FilterRow => ({ field: f.field, operator: f.operator, values: JSON.stringify(f.values) }));
    const { query, skipped } = visualQuery(r.id, v.id, view, top);
    const d = datasetOf(ctx, r.dataset_id);
    const data = await dax(d.ref, query);
    return `Visual "${v.title ?? v.name}"${why ? ` (Power BI refused the export: ${why}; queried with DAX from its fields and filters)` : " (queried with DAX from its fields and filters)"}${skipped ? `, ${skipped} filter(s) not expressible in DAX left out` : ""}:\n${rowsText(data, top)}\nQuery: ${query}`;
  },
});
