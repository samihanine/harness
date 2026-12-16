/**
 * Reports' rows changed in SQL: a report's structure rows (pages, visuals, fields, formats, filters, bookmarks, report
 * measures) are what Power BI holds, read only — only a report's name and description change. A Builder report is
 * changed through its folder's files (server/folders), never through rows. Also here: a report's model from its rows
 * and the kind of value of a format property (format_catalog), for the screens that read reports.
 */
import { onChange } from "../db/sql";
import { row, rows } from "../db";
import { modelOfRows } from "../library/datasets";
import type { ModelInfo } from "../pbi/model";

/* ----------------------------------- Model and catalog ----------------------------------- */

const models = new Map<number, { at: string; info: ModelInfo | undefined }>();
/** The model of a report from its rows (kept while its refresh date stays). */
export function reportModel(datasetId: number | null): ModelInfo | undefined {
  if (!datasetId) return undefined;
  const at = row<{ refreshed_at: string }>("SELECT refreshed_at FROM dataset WHERE id = ?", datasetId)?.refreshed_at ?? "";
  const known = models.get(datasetId);
  if (known && known.at === at) return known.info;
  const info = modelOfRows(datasetId);
  models.set(datasetId, { at, info });
  return info;
}

let catalog: Map<string, string> | undefined;
const catalogKey = (type: string, object: string, property: string) => `${type}|${object}|${property}`;
/** The kind of value of a format property (color, boolean, number, text, a|b|c), from format_catalog. */
export function valueType(type: string, object: string, property: string) {
  catalog ??= new Map(rows<{ visual_type: string; object: string; property: string; value_type: string }>("SELECT visual_type, object, property, value_type FROM format_catalog").map((r) => [catalogKey(r.visual_type, r.object, r.property), r.value_type]));
  return catalog.get(catalogKey(type, object, property));
}

/* ---------------------------------------- Checks ---------------------------------------- */

const STRUCTURE = new Set(["page", "visual", "visual_field", "visual_property", "page_property", "filter", "bookmark", "report_measure"]);

onChange("report", {
  check: (_conn, changes) => {
    // Rows removed with their report go with it.
    const removed = new Set(changes.filter((c) => c.table === "report" && c.op === "delete").map((c) => Number(c.before!.id)));
    const structural = changes.find((c) => STRUCTURE.has(c.table) && !(c.op === "delete" && removed.has(Number(c.element!.id))));
    if (structural) throw new Error(`Report ${structural.element!.id}: its ${structural.table} rows are read only (what Power BI holds). A Builder report is changed through its folder's files (report_outline, write_report_files).`);
    return [];
  },
});
