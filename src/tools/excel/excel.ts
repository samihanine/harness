/**
 * The Excel files of the project, changed freely — data, formulas, structure and formats — in few calls: the outline
 * first, then read only the ranges needed (or find a text), then every change of a step in ONE edit_excel call (all
 * applied or none, a version each). Formulas stay formulas (Excel computes them on opening); charts, pivot tables and
 * slicers of the file are kept (server/workbook/keep.ts).
 */
import { z } from "zod";
import { inProject, resolvePath } from "@server/projects";
import { changeBook, findCells, loadBook, outlineBook, readRanges, type Op } from "@server/workbook/engine";
import { changing } from "../files/common";
import { tool, type ToolContext } from "../tool";

const file = z.string().describe("The .xlsx's path in the project.");
/** An Excel file of the project. */
function bookPath(ctx: ToolContext, path: string) {
  const p = inProject(ctx.project, path);
  if (!/\.(xlsx|xlsm)$/i.test(p)) throw new Error(`${p} is not an .xlsx (an old .xls: convert it with a script or ask the user to save it as .xlsx).`);
  return { path: p, abs: resolvePath(ctx.project, p) };
}
const opened = (abs: string, path: string) => loadBook(abs).catch((e) => { throw (e as { code?: string }).code === "ENOENT" ? new Error(`No file ${path}: create_document type excel makes one.`) : e; });

export const excelOutline = tool({
  name: "excel_outline",
  description: "An Excel file in short: its sheets (used range, formulas, frozen panes, filters, merges, conditional formats, column widths) and each sheet's first rows. Start here.",
  args: z.object({ path: file, sheet: z.string().optional().describe("One sheet only."), rows: z.number().int().min(1).max(40).optional().describe("How many first rows per sheet (default 6).") }),
  async run(a, ctx) {
    return outlineBook(await opened(bookPath(ctx, a.path).abs, a.path), { sheet: a.sheet, rows: a.rows });
  },
});

export const readExcel = tool({
  name: "read_excel",
  description:
    "Read ranges of an Excel file in ONE call: each non-empty cell as A1=value (a formula as =… → its last result); `styles` adds each cell's format (font, fill, number format, alignment, borders). Ranges: \"Sheet!A1:F40\", \"A:C\" (whole columns, as far as used), \"5:9\". Or `find` a text in every cell (value or formula). Read only what you need.",
  args: z.object({
    path: file,
    sheet: z.string().optional().describe("The sheet of ranges without a sheet name (default: the first)."),
    ranges: z.array(z.string()).max(20).default([]),
    styles: z.boolean().optional(),
    find: z.string().optional(),
  }),
  async run(a, ctx) {
    const book = await opened(bookPath(ctx, a.path).abs, a.path);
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
    "Change an Excel file: a list of operations applied in order, ALL or none (the first that fails says why; nothing is saved), then saved as a version (undo_changes goes back). Its charts, pivot tables, slicers and macros are kept and follow the rows and columns moved (pivot tables refresh when Excel opens the file). Data: set (rows of values / formulas from a cell), fill_formula, clear, copy, sort, replace. Structure: insert_/delete_rows / _columns (formulas follow), add_sheet (empty or a copy), rename_sheet (formulas follow), delete_sheet, sheet (hide, tab color, place, gridlines, zoom), merge / unmerge, freeze, filter, hide rows / columns, validation (drop-downs), name (defined names), comment, link. Formats: style (font, fill, number format, alignment, wrap, borders), column_width (or auto), row_height, conditional_format. Put every change of a step in ONE call.",
  args: z.object({ path: file, operations: z.array(op).min(1).max(200) }),
  changes: true,
  async run(a, ctx) {
    const { path, abs } = bookPath(ctx, a.path);
    await opened(abs, path);
    ctx.status("Changing the workbook…");
    const ops = a.operations.map((o) => (o.op === "freeze" ? { ...o, rows: o.rows === undefined ? undefined : Number(o.rows) } : o.op === "row_height" || o.op === "hide" ? { ...o, rows: o.rows === undefined ? undefined : String(o.rows) } : o)) as unknown as Op[];
    const { value } = await changing(ctx, `Edit ${path}`, [path], () =>
      changeBook(abs, ops).catch((e) => {
        if (/^(EBUSY|EPERM|EACCES)$/.test((e as { code?: string }).code ?? "")) throw new Error(`${path} is open in Excel, which locks it: ask the user to close it there, then try again.`);
        throw e;
      }),
    );
    return `Saved ${path}: ${value.done.join("; ")}.${value.lost.length ? ` NOT kept (this library cannot write them): ${value.lost.join(", ")} — tell the user (undo_changes brings the file back).` : ""}`;
  },
});

export const EXCEL_TOOLS = [excelOutline, readExcel, editExcel];
