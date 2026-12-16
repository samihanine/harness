/** The rows the tools act on: a report or a semantic model the user may see, the screen's by default. */
import type { Ref } from "@shared/types";
import { row, rows } from "@server/db";
import { datasetRef, type DatasetRow } from "@server/library/datasets";
import { reportRef, type ReportRow } from "@server/library/reports";
import type { ToolContext } from "../tool";

const visible = "(public = 1 OR owner_id = ?)";

/** The reports of the conversation: its element, then its inspirations. */
export function reportIds(ctx: ToolContext) {
  const ids: number[] = [];
  if (ctx.item?.kind === "report") ids.push(ctx.item.id);
  for (const i of ctx.scope.inspirations ?? []) if (i.kind === "report") ids.push(i.id);
  return [...new Set(ids)];
}

/** A report row (the one given, else the screen's). */
export function reportOf(ctx: ToolContext, id?: number): ReportRow & { ref: Ref } {
  const wanted = id ?? reportIds(ctx)[0];
  if (!wanted) throw new Error("No report here: give report_id (SELECT id, name FROM report).");
  const r = row<ReportRow>(`SELECT * FROM report WHERE id = ? AND ${visible}`, wanted, ctx.userId);
  if (!r) throw new Error(`No report ${wanted}.`);
  if (!r.pbi_id) throw new Error(`Report ${wanted} is not in Power BI yet.`);
  return { ...r, ref: reportRef(r) };
}

/** The semantic models of the conversation: its report's, its analysis's sources', its inspirations, its assistant's. */
export function datasetIds(ctx: ToolContext) {
  const ids: number[] = [];
  const item = ctx.item;
  if (item?.kind === "dataset") ids.push(item.id);
  if (item?.kind === "report") ids.push(...rows<{ id: number }>("SELECT dataset_id AS id FROM report WHERE id = ? AND dataset_id IS NOT NULL", item.id).map((r) => r.id));
  if (item?.kind === "analysis") ids.push(...rows<{ id: number }>("SELECT DISTINCT dataset_id AS id FROM source WHERE analysis_id = ? AND dataset_id IS NOT NULL", item.id).map((r) => r.id));
  for (const i of ctx.scope.inspirations ?? []) {
    if (i.kind === "dataset") ids.push(i.id);
    if (i.kind === "report") ids.push(...rows<{ id: number }>("SELECT dataset_id AS id FROM report WHERE id = ? AND dataset_id IS NOT NULL", i.id).map((r) => r.id));
  }
  return [...new Set(ids)];
}

/** A semantic model row (the one given, else the only one of the conversation). */
export function datasetOf(ctx: ToolContext, id?: number): DatasetRow & { ref: Ref } {
  let wanted = id;
  if (!wanted) {
    const ids = datasetIds(ctx);
    if (ids.length !== 1) throw new Error(ids.length ? `Several semantic models: give dataset_id, one of ${ids.join(", ")}.` : "No semantic model here: give dataset_id (SELECT id, name FROM dataset).");
    wanted = ids[0];
  }
  const d = row<DatasetRow>(`SELECT * FROM dataset WHERE id = ? AND ${visible}`, wanted, ctx.userId);
  if (!d) throw new Error(`No semantic model ${wanted} (dataset.id: SELECT id, name FROM dataset).`);
  return { ...d, ref: datasetRef(d) };
}
