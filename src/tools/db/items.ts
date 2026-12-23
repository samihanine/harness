/** The rows the Power BI tools act on: a report or a semantic model of the library the user may see. */
import type { Ref } from "@shared/types";
import { row } from "@server/db";
import { allowedSql } from "@server/library/access";
import { datasetRef, type DatasetRow } from "@server/library/datasets";
import { reportRef, type ReportRow } from "@server/library/reports";
import type { ToolContext } from "../tool";

/** Of the library, and allowed in this project. */
const visible = (kind: "report" | "dataset") => `(public = 1 OR owner_id = ?)${allowedSql(kind)}`;

/** A report of the library. */
export function reportOf(ctx: ToolContext, id: number): ReportRow & { ref: Ref } {
  const r = row<ReportRow>(`SELECT * FROM report WHERE id = ? AND kind = 'library' AND ${visible("report")}`, id, ctx.userId);
  if (!r) throw new Error(`No report ${id} in the library (SELECT id, name FROM report).`);
  if (!r.pbi_id) throw new Error(`Report ${id} has no Power BI link.`);
  return { ...r, ref: reportRef(r) };
}

/** A semantic model of the library (the only one when there is one). */
export function datasetOf(ctx: ToolContext, id?: number): DatasetRow & { ref: Ref } {
  const all = id ? undefined : row<{ n: number; id: number }>(`SELECT count(*) AS n, max(id) AS id FROM dataset WHERE ${visible("dataset")}`, ctx.userId);
  if (!id && all?.n !== 1) throw new Error("Give dataset_id (SELECT id, name FROM dataset; a report's: report.dataset_id).");
  const d = row<DatasetRow>(`SELECT * FROM dataset WHERE id = ? AND ${visible("dataset")}`, id ?? all!.id, ctx.userId);
  if (!d) throw new Error(`No semantic model ${id} (dataset.id: SELECT id, name FROM dataset).`);
  return { ...d, ref: datasetRef(d) };
}
