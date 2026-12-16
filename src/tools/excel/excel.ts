/**
 * The Excel screen's tools: a workbook the user uploaded, changed freely — data, formulas, structure and formats — in
 * few calls: the outline first, then read only the ranges needed (or find a text), then every change of a step in ONE
 * edit_excel call (all applied or none, each call undoable). Formulas stay formulas (Excel computes them on opening).
 */
import { z } from "zod";
import { row } from "@server/db";
import { readStoredFile } from "@server/files";
import { applyOps, createWorkbook, findCells, forgetBook, loadBook, outlineBook, readRanges, saveBook, undoBook, type Op } from "@server/workbook/engine";
import { adoptItem } from "../db/sql";
import { tool, type ToolContext } from "../tool";

/** The workbook the tool works on: the one given, else the conversation's (or the last one it made). */
function workbookOf(ctx: ToolContext, id?: number, write = false) {
  const made = ctx.writable.filter((w) => "kind" in w && w.kind === "workbook").map((w) => Number((w as { id: number }).id));
  const wanted = id ?? (ctx.item?.kind === "workbook" ? ctx.item.id : made[made.length - 1]);
  if (!wanted) throw new Error("No workbook here: the user uploads one on the Excel screen, or make one with create_workbook (an attached file, or empty).");
  const r = row<{ owner_id: number }>("SELECT owner_id FROM workbook WHERE id = ?", wanted);
  if (!r || r.owner_id !== ctx.userId) throw new Error(`Workbook ${wanted} is not one of the user's.`);
  if (write && !made.includes(wanted)) throw new Error(`Workbook ${wanted} cannot be changed in this conversation.`);
  return wanted;
}

export const createWorkbookTool = tool({
  name: "create_workbook",
  description: "Make a workbook for this conversation: from an Excel file attached in the chat (its file id), or empty. It becomes the conversation's workbook (excel_outline, edit_excel).",
  args: z.object({ name: z.string().trim().min(1).max(120), file_id: z.string().optional() }),
  changes: true,
  async run(a, ctx) {
    if (ctx.item && ctx.conversation.screen !== "teams") throw new Error(`This conversation already works on ${ctx.item.kind} ${ctx.item.id}: a new workbook is made in a new conversation.`);
    const data = a.file_id ? (await readStoredFile(a.file_id.replace(/^file:/, ""))).data : undefined;
    const id = await createWorkbook(a.name, ctx.userId, data);
    adoptItem(ctx, { kind: "workbook", id });
    return `Workbook ${id} "${a.name}" made${data ? " from the file" : " (one empty sheet)"}.\n${outlineBook(await loadBook(id))}`;
  },
});

export const excelOutline = tool({
  name: "excel_outline",
  description: "The workbook in short: its sheets (used range, formulas, frozen panes, filters, merges, conditional formats, column widths) and each sheet's first rows. Start here.",
  args: z.object({ workbook_id: z.number().int().optional(), sheet: z.string().optional().describe("One sheet only."), rows: z.number().int().min(1).max(40).optional().describe("How many first rows per sheet (default 6).") }),
  async run(a, ctx) {
    return outlineBook(await loadBook(workbookOf(ctx, a.workbook_id)), { sheet: a.sheet, rows: a.rows });
  },
});

export const readExcel = tool({
  name: "read_excel",
  description:
    "Read ranges of the workbook in ONE call: each non-empty cell as A1=value (a formula as =… → its last result); `styles` adds each cell's format (font, fill, number format, alignment, borders). Ranges: \"Sheet!A1:F40\", \"A:C\" (whole columns, as far as used), \"5:9\". Or `find` a text in every cell (value or formula). Read only what you need.",
  args: z.object({
    workbook_id: z.number().int().optional(),
    sheet: z.string().optional().describe("The sheet of ranges without a sheet name (default: the first)."),
    ranges: z.array(z.string()).max(20).default([]),
    styles: z.boolean().optional(),
    find: z.string().optional(),
  }),
  async run(a, ctx) {
    const book = await loadBook(workbookOf(ctx, a.workbook_id));
    const parts = [a.ranges.length ? readRanges(book, a.ranges, { sheet: a.sheet, styles: a.styles }) : "", a.find ? findCells(book, a.find, a.sheet) : ""].filter(Boolean);
    return parts.join("\n\n") || "Give ranges or find.";
  },
});

const style = z
  .object({
    bold: z.boolean(), italic: z.boolean(), underline: z.boolean(), strike: z.boolean(), size: z.number(), font: z.string(), color: z.string().describe("#RRGGBB"),
    fill: z.string().nullable().describe("Background #RRGGBB (null: none)."),
    number_format: z.string().describe('Excel format: "#,##0", "#,##0.00", "0.0%", "€#,##0;[Red]-€#,##0", "dd/mm/yyyy", "@"…'),
    align: z.enum(["left", "center", "right", "fill", "justify", "centerContinuous", "distributed"]), valign: z.enum(["top", "middle", "bottom"]), wrap: z.boolean(), indent: z.number(), rotate: z.number(),
    border: z.object({ sides: z.enum(["all", "outline", "top", "bottom", "left", "right", "inner", "none"]).optional(), style: z.enum(["thin", "medium", "thick", "dashed", "dotted", "double", "hair"]).optional(), color: z.string().optional() }),
  })
  .partial();

const op = z.object({
  op: z.enum(["set", "fill_formula", "clear", "style", "column_width", "row_height", "insert_rows", "delete_rows", "insert_columns", "delete_columns", "merge", "unmerge", "freeze", "filter", "add_sheet", "rename_sheet", "delete_sheet", "sheet", "hide", "conditional_format", "validation", "sort", "copy", "replace", "name", "comment", "link"]),
  sheet: z.string().optional().describe("The sheet (default: the first; or name it in the range: \"Data!A1\")."),
  cell: z.string().optional().describe("set: the top-left cell of `values`; comment / link: the cell."),
  values: z.array(z.array(z.any())).optional().describe('set: rows of values from `cell` — numbers, text, true/false, dates "2026-03-31", formulas "=SUM(B2:B9)", null to empty a cell.'),
  range: z.string().nullable().optional().describe("The range of fill_formula, clear, style, merge, unmerge, filter (null: none), conditional_format, validation, sort, replace, name (null: remove)."),
  formula: z.string().optional().describe("fill_formula: the formula of the range's first cell, e.g. \"=B2*C2\" (relative references move down and across like Excel's fill; $ keeps them)."),
  what: z.enum(["values", "formats", "all"]).optional().describe("clear: values (default), formats or all."),
  style: style.optional(),
  columns: z.string().optional().describe('column_width / hide: "A" or "B:F".'),
  rows: z.union([z.string(), z.number()]).optional().describe('row_height / hide: "1" or "2:5"; freeze: the number of rows kept on top.'),
  width: z.number().optional(), auto: z.boolean().optional().describe("column_width: fit the content."), height: z.number().optional(),
  at: z.union([z.number(), z.string()]).optional().describe("insert_/delete_rows: the row number; insert_/delete_columns: the column letter. Formulas follow."),
  count: z.number().int().optional(),
  name: z.string().optional().describe("add_sheet / rename_sheet: the new name; name: the defined name."),
  copy_of: z.string().optional().describe("add_sheet: copy this sheet (values, formats, sizes)."),
  position: z.number().int().optional().describe("add_sheet / sheet: its place (1 = first)."),
  hidden: z.boolean().optional(), tab_color: z.string().nullable().optional(), gridlines: z.boolean().optional(), zoom: z.number().optional(),
  rule: z
    .object({
      type: z.enum(["cell", "formula", "color_scale", "data_bar", "top", "bottom", "text"]),
      operator: z.enum(["greaterThan", "lessThan", "between", "equal", "notEqual", "greaterThanOrEqual", "lessThanOrEqual"]).optional(),
      values: z.array(z.union([z.string(), z.number()])).optional(), formula: z.string().optional().describe("type formula: true for the cells to format, written for the range's first cell (e.g. \"$D2<0\")."),
      text: z.string().optional(), count: z.number().optional(), percent: z.boolean().optional(), colors: z.array(z.string()).optional().describe("color_scale: 2 or 3 colors low → high; data_bar: its color."),
      style: style.optional().describe("cell / formula / top / bottom / text: fill, color, bold, number_format."),
    })
    .optional(),
  list: z.array(z.string()).optional().describe("validation: the allowed values (a drop-down)."),
  source: z.string().optional().describe("validation: a range holding the allowed values, e.g. \"=Lists!$A$2:$A$20\"."),
  type: z.enum(["whole", "decimal", "date", "textLength"]).optional(), operator: z.string().optional(), message: z.string().optional(),
  by: z.string().optional().describe("sort: the column letter."), descending: z.boolean().optional(),
  from: z.string().optional(), to: z.string().optional(), formats_only: z.boolean().optional().describe("copy: from range → to top-left cell (values and formats; a format painter with formats_only)."),
  find: z.string().optional(), with: z.string().optional(), formulas: z.boolean().optional().describe("replace: in formulas too."),
  text: z.string().nullable().optional().describe("comment: the note (null removes it); link: the text shown."),
  url: z.string().optional(),
});

export const editExcel = tool({
  name: "edit_excel",
  description:
    "Change the workbook: a list of operations applied in order, ALL or none (the first that fails says why; nothing is saved), then saved as a new version (undo_excel goes back). Data: set (rows of values / formulas from a cell), fill_formula, clear, copy, sort, replace. Structure: insert_/delete_rows / _columns (formulas follow), add_sheet (empty or a copy), rename_sheet (formulas follow), delete_sheet, sheet (hide, tab color, place, gridlines, zoom), merge / unmerge, freeze, filter, hide rows / columns, validation (drop-downs), name (defined names), comment, link. Formats: style (font, fill, number format, alignment, wrap, borders), column_width (or auto), row_height, conditional_format. Put every change of a step in ONE call.",
  args: z.object({ workbook_id: z.number().int().optional(), operations: z.array(op).min(1).max(200) }),
  changes: true,
  async run(a, ctx) {
    const id = workbookOf(ctx, a.workbook_id, true);
    ctx.status("Changing the workbook…");
    const book = await loadBook(id);
    const ops = a.operations.map((o) => (o.op === "freeze" ? { ...o, rows: o.rows === undefined ? undefined : Number(o.rows) } : o.op === "row_height" || o.op === "hide" ? { ...o, rows: o.rows === undefined ? undefined : String(o.rows) } : o)) as unknown as Op[];
    let done: string[];
    try {
      done = applyOps(book, ops);
    } catch (e) {
      // Refused: the file was not written; the half-changed workbook in memory is dropped.
      forgetBook(id);
      throw e;
    }
    const version = await saveBook(id, book);
    ctx.effect("workbook", { id, version });
    return `Saved (version ${version}): ${done.join("; ")}.`;
  },
});

export const undoExcel = tool({
  name: "undo_excel",
  description: "Take back the last edit_excel call(s) of the workbook (the earlier version comes back whole).",
  args: z.object({ workbook_id: z.number().int().optional(), steps: z.number().int().min(1).max(10).optional() }),
  changes: true,
  async run(a, ctx) {
    const id = workbookOf(ctx, a.workbook_id, true);
    const version = await undoBook(id, a.steps ?? 1);
    ctx.effect("workbook", { id, version });
    return `Back to version ${version}.`;
  },
});

export const EXCEL_TOOLS = [excelOutline, readExcel, editExcel, undoExcel];
