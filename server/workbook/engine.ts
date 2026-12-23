/**
 * The Excel files of a project (.xlsx, .xlsm), read and changed with ExcelJS — values and formulas, the structure
 * (sheets, rows, columns, merges, freeze panes, filters, validations) and the formats (fonts, fills, borders, number
 * formats, widths, conditional formats) — as a list of operations applied in one go. What ExcelJS does not write
 * (charts, pivot tables, slicers, names, macros…) is put back from the file as it was (server/workbook/keep.ts). The
 * loaded workbook stays in memory between the assistant's calls while its file does not change. Formulas are written as
 * formulas: Excel computes them when the file is opened (the results already in the file are shown meanwhile).
 */
import ExcelJS from "exceljs";
import { mkdir, readFile, stat, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { keepParts, readable } from "./keep";
import { colName, colNumber, follow, type Step } from "./refs";

/* ------------------------------------------ Files ------------------------------------------ */

const cache = new Map<string, { stamp: string; book: ExcelJS.Workbook }>();
const KEPT = 6;

async function parse(data: Uint8Array | ArrayBuffer) {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load((await readable(data instanceof Uint8Array ? data : new Uint8Array(data))) as never);
  return book;
}
const stampOf = async (file: string) => {
  const s = await stat(file);
  return `${s.mtimeMs}:${s.size}`;
};
function keep(file: string, stamp: string, book: ExcelJS.Workbook) {
  cache.delete(file);
  cache.set(file, { stamp, book });
  if (cache.size > KEPT) cache.delete(cache.keys().next().value!);
}

/** The workbook as its file is now (from memory when it did not change since). */
export async function loadBook(file: string) {
  const stamp = await stampOf(file);
  const kept = cache.get(file);
  if (kept?.stamp === stamp) return kept.book;
  const book = await parse(await readFile(file));
  keep(file, stamp, book);
  return book;
}

/** A workbook's bytes, computed again by Excel when it opens the file (formulas written here have no result yet). */
async function bytesOf(book: ExcelJS.Workbook) {
  book.calcProperties = { ...(book.calcProperties ?? {}), fullCalcOnLoad: true };
  for (const ws of book.worksheets) syncTables(ws);
  return new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer);
}

/** A new workbook file (one empty sheet). */
export async function newBook(file: string, sheet = "Sheet1") {
  const book = new ExcelJS.Workbook();
  book.addWorksheet(sheet);
  await mkdir(dirname(file), { recursive: true });
  await writeFile(file, await bytesOf(book));
}

/** Applies operations on a file and writes it: all or none. Returns what was done and what could not be kept. */
export async function changeBook(file: string, ops: Op[]) {
  const original = new Uint8Array(await readFile(file));
  const book = await loadBook(file);
  // In memory only once written: a change failed half-way is read again from the file.
  cache.delete(file);
  const steps: Step[] = [];
  const done = applyOps(book, ops, steps);
  const names = new Set(ops.flatMap((o) => (o.op === "name" ? [o.name] : [])));
  const { data, lost } = await keepParts(original, await bytesOf(book), book, steps, names);
  await writeFile(file, data);
  keep(file, await stampOf(file), book);
  return { book, done, lost };
}

/* ------------------------------------------ Addresses ------------------------------------------ */


export type Box = { top: number; left: number; bottom: number; right: number };

/** A range: A1, A1:C9, A:C (whole columns, to the sheet's last row), 2:5 (whole rows, to its last column). */
export function boxOf(ws: ExcelJS.Worksheet, ref: string): Box {
  const r = ref.replace(/\$/g, "").trim().toUpperCase();
  const lastRow = Math.max(ws.actualRowCount ? ws.rowCount : 1, 1);
  const lastCol = Math.max(ws.columnCount, 1);
  let m = r.match(/^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/);
  if (m) {
    const [a, b] = [{ c: colNumber(m[1]), r: Number(m[2]) }, m[3] ? { c: colNumber(m[3]), r: Number(m[4]) } : { c: colNumber(m[1]), r: Number(m[2]) }];
    return { top: Math.min(a.r, b.r), left: Math.min(a.c, b.c), bottom: Math.max(a.r, b.r), right: Math.max(a.c, b.c) };
  }
  m = r.match(/^([A-Z]{1,3}):([A-Z]{1,3})$/);
  if (m) return { top: 1, left: Math.min(colNumber(m[1]), colNumber(m[2])), bottom: lastRow, right: Math.max(colNumber(m[1]), colNumber(m[2])) };
  m = r.match(/^(\d+):(\d+)$/);
  if (m) return { top: Math.min(Number(m[1]), Number(m[2])), left: 1, bottom: Math.max(Number(m[1]), Number(m[2])), right: lastCol };
  throw new Error(`"${ref}" is not a range (A1, A1:C9, A:C or 2:5).`);
}
export const refOf = (b: Box) => (b.top === b.bottom && b.left === b.right ? `${colName(b.left)}${b.top}` : `${colName(b.left)}${b.top}:${colName(b.right)}${b.bottom}`);

function sheetOf(book: ExcelJS.Workbook, name?: string) {
  if (!name) return book.worksheets[0];
  const ws = book.getWorksheet(name) ?? book.worksheets.find((w) => w.name.toLowerCase() === name.toLowerCase());
  if (!ws) throw new Error(`No sheet "${name}". Sheets: ${book.worksheets.map((w) => `"${w.name}"`).join(", ")}.`);
  return ws;
}

/** "Sheet!A1:B2" or "A1:B2" (with `sheet`) → the sheet and the range. */
function target(book: ExcelJS.Workbook, sheet: string | undefined, ref: string) {
  const m = ref.match(/^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/);
  const ws = sheetOf(book, m ? (m[1]?.replace(/''/g, "'") ?? m[2]) : sheet);
  return { ws, box: boxOf(ws, m ? m[3] : ref) };
}

const eachCell = (ws: ExcelJS.Worksheet, b: Box, f: (cell: ExcelJS.Cell, r: number, c: number) => void) => {
  for (let r = b.top; r <= b.bottom; r++) for (let c = b.left; c <= b.right; c++) f(ws.getCell(r, c), r, c);
};

/* ------------------------------------------ Reading ------------------------------------------ */

/** A cell's value as short text: its formula (and its last result), a date, rich text as text, an error. */
export function cellText(v: ExcelJS.CellValue, withFormula = true): string {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) return v.toISOString().replace(/T00:00:00\.000Z$/, "").replace(/\.000Z$/, "");
  if (typeof v === "object") {
    if ("formula" in v || "sharedFormula" in v) {
      const f = (v as ExcelJS.CellFormulaValue).formula ?? `(shared) ${(v as ExcelJS.CellSharedFormulaValue).sharedFormula}`;
      const res = (v as ExcelJS.CellFormulaValue).result;
      const shown = res === undefined || res === null ? "" : cellText(res as ExcelJS.CellValue, false);
      return withFormula ? `=${f}${shown !== "" ? ` → ${shown}` : ""}` : shown;
    }
    if ("richText" in v) return v.richText.map((t) => t.text).join("");
    if ("hyperlink" in v) return `${cellText((v as ExcelJS.CellHyperlinkValue).text as ExcelJS.CellValue)} <${(v as ExcelJS.CellHyperlinkValue).hyperlink}>`;
    if ("error" in v) return String((v as ExcelJS.CellErrorValue).error);
    if ("text" in v) return String((v as { text: unknown }).text);
    return JSON.stringify(v);
  }
  return String(v);
}

/** The used part of a sheet. */
export function usedBox(ws: ExcelJS.Worksheet): Box | undefined {
  let top = 0, left = 0, bottom = 0, right = 0;
  ws.eachRow({ includeEmpty: false }, (r, n) => {
    r.eachCell({ includeEmpty: false }, (c, col) => {
      if (c.value === null || c.value === undefined || c.value === "") return;
      top = top ? Math.min(top, n) : n;
      bottom = Math.max(bottom, n);
      left = left ? Math.min(left, col) : col;
      right = Math.max(right, col);
    });
  });
  return top ? { top, left, bottom, right } : undefined;
}

const cut = (s: string, n = 60) => (s.length > n ? `${s.slice(0, n)}…` : s);

/** The workbook in short: each sheet's used range, frozen panes, merges, filters, formats, and its first rows. */
export function outlineBook(book: ExcelJS.Workbook, o: { sheet?: string; rows?: number } = {}) {
  const sheets = o.sheet ? [sheetOf(book, o.sheet)] : book.worksheets;
  const head = `${book.worksheets.length} sheet(s): ${book.worksheets.map((w) => `"${w.name}"${w.state !== "visible" ? ` (${w.state})` : ""}`).join(", ")}. Defined names: ${(book.definedNames as unknown as { model: { name: string; ranges: string[] }[] }).model.map((d) => `${d.name}=${d.ranges.join(",")}`).join(", ") || "-"}.`;
  const parts = sheets.map((ws) => {
    const used = usedBox(ws);
    const view = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
    const merges = Object.keys((ws as unknown as { _merges: Record<string, unknown> })._merges ?? {});
    const cf = ((ws as unknown as { conditionalFormattings?: { ref: string }[] }).conditionalFormattings ?? []).map((c) => c.ref);
    let formulas = 0;
    if (used) eachCell(ws, used, (c) => void (c.formula || (c.value as { sharedFormula?: string })?.sharedFormula ? formulas++ : 0));
    const widths = Array.from({ length: Math.min(used?.right ?? 0, 30) }, (_, i) => ws.getColumn(i + 1).width).map((w, i) => (w ? `${colName(i + 1)}:${Math.round(w)}` : "")).filter(Boolean);
    const lines = [
      `\nSheet "${ws.name}" — used ${used ? refOf(used) : "nothing"} (${used ? used.bottom - used.top + 1 : 0} rows × ${used ? used.right - used.left + 1 : 0} columns), ${formulas} formula(s)${view?.state === "frozen" ? `, frozen at ${colName((view.xSplit ?? 0) + 1)}${(view.ySplit ?? 0) + 1}` : ""}${ws.autoFilter ? `, filter ${typeof ws.autoFilter === "string" ? ws.autoFilter : JSON.stringify(ws.autoFilter)}` : ""}${merges.length ? `, merged ${merges.slice(0, 12).join(" ")}${merges.length > 12 ? ` +${merges.length - 12}` : ""}` : ""}${cf.length ? `, conditional formats on ${cf.join(" ")}` : ""}${ws.properties.tabColor ? `, tab ${(ws.properties.tabColor as { argb?: string }).argb}` : ""}.`,
      widths.length ? `Column widths: ${widths.join(" ")}` : "",
    ];
    if (used) {
      const last = Math.min(used.bottom, used.top + (o.rows ?? 6) - 1);
      const right = Math.min(used.right, used.left + 25);
      lines.push(`First rows${right < used.right ? ` (columns ${colName(used.left)}–${colName(right)})` : ""}:`);
      for (let r = used.top; r <= last; r++) {
        const cells: string[] = [];
        for (let c = used.left; c <= right; c++) {
          const t = cellText(ws.getCell(r, c).value);
          if (t) cells.push(`${colName(c)}${r}=${cut(t)}`);
        }
        if (cells.length) lines.push(cells.join(" | "));
      }
      if (used.bottom > last) lines.push(`… ${used.bottom - last} more row(s) to ${used.bottom}.`);
    }
    return lines.filter(Boolean).join("\n");
  });
  return [head, ...parts].join("\n").slice(0, 24_000);
}

const argb = (c?: Partial<ExcelJS.Color>) => (c?.argb ? `#${c.argb.slice(-6)}` : c?.theme !== undefined ? `theme${c.theme}` : undefined);

/** A cell's format in short (only what is set). */
function styleText(cell: ExcelJS.Cell) {
  const s = cell.style ?? {};
  const out: string[] = [];
  const f = s.font;
  if (f) {
    const bits = [f.bold && "bold", f.italic && "italic", f.underline && "underline", f.size && `${f.size}pt`, f.name, argb(f.color)].filter(Boolean);
    if (bits.length) out.push(`font ${bits.join(" ")}`);
  }
  const fill = s.fill as ExcelJS.FillPattern | undefined;
  if (fill?.type === "pattern" && fill.pattern !== "none" && fill.fgColor) out.push(`fill ${argb(fill.fgColor)}`);
  if (s.numFmt && s.numFmt !== "General") out.push(`format "${s.numFmt}"`);
  const a = s.alignment;
  if (a) {
    const bits = [a.horizontal, a.vertical && `v-${a.vertical}`, a.wrapText && "wrap", a.indent && `indent ${a.indent}`, a.textRotation && `rotate ${a.textRotation}`].filter(Boolean);
    if (bits.length) out.push(`align ${bits.join(" ")}`);
  }
  const b = s.border;
  if (b) {
    const sides = (["top", "left", "bottom", "right"] as const).filter((k) => b[k]?.style).map((k) => `${k} ${b[k]!.style}`);
    if (sides.length) out.push(`border ${sides.join(", ")}`);
  }
  return out.join("; ");
}

/** Ranges as text, row by row: each non-empty cell with its value (formulas as =… → last result); formats with `styles`. */
export function readRanges(book: ExcelJS.Workbook, ranges: string[], o: { sheet?: string; styles?: boolean; max?: number } = {}) {
  const max = o.max ?? 28_000;
  const out: string[] = [];
  let size = 0;
  for (const ref of ranges) {
    const { ws, box } = target(book, o.sheet, ref);
    const used = usedBox(ws);
    // Whole rows or columns: only as far as the sheet is used.
    const b = used ? { ...box, bottom: Math.min(box.bottom, used.bottom), right: Math.min(box.right, Math.max(used.right, box.left)) } : box;
    out.push(`"${ws.name}"!${refOf(b)}:`);
    for (let r = b.top; r <= b.bottom; r++) {
      const cells: string[] = [];
      for (let c = b.left; c <= b.right; c++) {
        const cell = ws.getCell(r, c);
        const t = cellText(cell.value);
        const st = o.styles ? styleText(cell) : "";
        if (t || st) cells.push(`${colName(c)}${r}=${t}${st ? ` {${st}}` : ""}`);
      }
      if (!cells.length) continue;
      const line = cells.join(" | ");
      if (size + line.length > max) {
        out.push(`… (cut at ${max} characters: read from row ${r} in another call, or fewer columns)`);
        return out.join("\n");
      }
      size += line.length;
      out.push(line);
    }
  }
  return out.join("\n");
}

/** Cells whose value or formula contains a text (case ignored). */
export function findCells(book: ExcelJS.Workbook, text: string, sheet?: string, max = 200) {
  const want = text.toLowerCase();
  const found: string[] = [];
  for (const ws of sheet ? [sheetOf(book, sheet)] : book.worksheets) {
    ws.eachRow({ includeEmpty: false }, (r, n) =>
      r.eachCell({ includeEmpty: false }, (c, col) => {
        const t = cellText(c.value);
        if (found.length < max && t.toLowerCase().includes(want)) found.push(`"${ws.name}"!${colName(col)}${n}=${cut(t, 80)}`);
      }),
    );
  }
  return found.length ? found.join("\n") + (found.length >= max ? `\n… (first ${max})` : "") : `Nothing contains "${text}".`;
}

/* ------------------------------------------ Changes ------------------------------------------ */

/** A color: #RRGGBB, RRGGBB or a few names → ExcelJS's ARGB. */
function color(c: string) {
  const names: Record<string, string> = { black: "000000", white: "FFFFFF", red: "C00000", green: "00B050", blue: "0070C0", yellow: "FFFF00", orange: "FFC000", grey: "808080", gray: "808080" };
  const hex = names[c.toLowerCase()] ?? c.replace(/^#/, "");
  if (!/^[0-9a-f]{6}([0-9a-f]{2})?$/i.test(hex)) throw new Error(`"${c}" is not a color (#RRGGBB).`);
  return { argb: (hex.length === 6 ? `FF${hex}` : hex).toUpperCase() };
}

export type Style = {
  bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; size?: number; font?: string; color?: string;
  fill?: string | null; number_format?: string;
  align?: "left" | "center" | "right" | "fill" | "justify" | "centerContinuous" | "distributed"; valign?: "top" | "middle" | "bottom"; wrap?: boolean; indent?: number; rotate?: number;
  border?: { sides?: "all" | "outline" | "top" | "bottom" | "left" | "right" | "inner" | "none"; style?: "thin" | "medium" | "thick" | "dashed" | "dotted" | "double" | "hair"; color?: string };
};

function applyStyle(ws: ExcelJS.Worksheet, b: Box, s: Style) {
  eachCell(ws, b, (cell, r, c) => {
    if ([s.bold, s.italic, s.underline, s.strike, s.size, s.font, s.color].some((x) => x !== undefined))
      cell.font = { ...(cell.font ?? {}), ...(s.bold !== undefined && { bold: s.bold }), ...(s.italic !== undefined && { italic: s.italic }), ...(s.underline !== undefined && { underline: s.underline }), ...(s.strike !== undefined && { strike: s.strike }), ...(s.size && { size: s.size }), ...(s.font && { name: s.font }), ...(s.color && { color: color(s.color) }) };
    if (s.fill === null) cell.fill = { type: "pattern", pattern: "none" };
    else if (s.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: color(s.fill), bgColor: color(s.fill) };
    if (s.number_format !== undefined) cell.numFmt = s.number_format;
    if ([s.align, s.valign, s.wrap, s.indent, s.rotate].some((x) => x !== undefined))
      cell.alignment = { ...(cell.alignment ?? {}), ...(s.align && { horizontal: s.align }), ...(s.valign && { vertical: s.valign }), ...(s.wrap !== undefined && { wrapText: s.wrap }), ...(s.indent !== undefined && { indent: s.indent }), ...(s.rotate !== undefined && { textRotation: s.rotate }) };
    if (s.border) {
      const line = s.border.sides === "none" ? undefined : { style: s.border.style ?? "thin", color: color(s.border.color ?? "#000000") };
      const sides = s.border.sides ?? "all";
      const edge = { top: r === b.top, bottom: r === b.bottom, left: c === b.left, right: c === b.right };
      const want = (k: "top" | "bottom" | "left" | "right") => sides === "all" || sides === "none" || sides === k || (sides === "outline" && edge[k]) || (sides === "inner" && !edge[k]);
      const border = { ...(cell.border ?? {}) } as Partial<ExcelJS.Borders>;
      for (const k of ["top", "bottom", "left", "right"] as const) if (want(k)) (border as any)[k] = line;
      cell.border = border;
    }
  });
}

/** A value from the assistant: "=…" a formula, an ISO date a date, else as given. */
function valueOf(v: unknown): ExcelJS.CellValue {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "string" && v.startsWith("=") && v.length > 1) return { formula: v.slice(1) } as ExcelJS.CellFormulaValue;
  if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}(T[\d:.]+Z?)?$/.test(v)) return new Date(v.length === 10 ? `${v}T00:00:00Z` : v);
  if (typeof v === "number" || typeof v === "boolean" || typeof v === "string") return v;
  return String(v);
}

/** A formula cell shared with the ones above it (Excel's compact writing) gets its own formula: rows can then move. */
function ownFormulas(book: ExcelJS.Workbook) {
  for (const ws of book.worksheets)
    ws.eachRow({ includeEmpty: false }, (r) =>
      r.eachCell({ includeEmpty: false }, (cell) => {
        const v = cell.value as { sharedFormula?: string; result?: unknown; shareType?: string } | null;
        if (v && typeof v === "object" && (v.sharedFormula || v.shareType === "shared")) cell.value = { formula: cell.formula, result: v.result } as ExcelJS.CellFormulaValue;
      }),
    );
}

const boxText = (b: { top: number; left: number; bottom: number; right: number }) => `${colName(b.left)}${b.top}:${colName(b.right)}${b.bottom}`;

/** Rows or columns inserted (by > 0) or removed (by < 0) in a sheet: its cells, and everything that names them (formulas, merges, filters, formats, validations, tables). */
function restructure(book: ExcelJS.Workbook, ws: ExcelJS.Worksheet, kind: "row" | "col", at: number, by: number) {
  const step: Step = { kind, sheet: ws.name, at, by };
  const inner = ws as unknown as { dataValidations: { model: Record<string, unknown> }; conditionalFormattings: { ref: string }[]; tables: Record<string, unknown> };
  for (const t of tablesOf(ws)) {
    const b = t.box;
    const headerRow = kind === "row" && by < 0 && at <= b.top && at - by - 1 >= b.top && at - by - 1 < b.bottom;
    if (headerRow) throw new Error(`Row ${b.top} is the header of the table "${t.model.name}": remove the table's other rows, or the whole table.`);
  }
  ownFormulas(book);
  const merges = [...((ws.model as unknown as { merges?: string[] }).merges ?? [])];
  for (const m of merges) ws.unMergeCells(m);
  const tables = tablesOf(ws).map((t) => ({ ...t, was: boxText(t.box) }));
  if (kind === "row") by > 0 ? ws.spliceRows(at, 0, ...Array.from({ length: by }, () => [] as unknown[])) : ws.spliceRows(at, -by);
  else by > 0 ? ws.spliceColumns(at, 0, ...Array.from({ length: by }, () => [] as unknown[])) : ws.spliceColumns(at, -by);
  const moved = (ref: string) => {
    const r = ref.split(/\s+/).map((x) => follow(x, step, ws.name)).filter((x) => !x.includes("#REF!"));
    return r.length ? r.join(" ") : undefined;
  };
  for (const m of merges) {
    const r = moved(m);
    if (r && /:/.test(r) && r.split(":")[0] !== r.split(":")[1]) ws.mergeCells(r);
  }
  if (typeof ws.autoFilter === "string") ws.autoFilter = moved(ws.autoFilter) as never;
  if (ws.pageSetup?.printArea) ws.pageSetup.printArea = ws.pageSetup.printArea.split("&&").map((r) => moved(r)).filter(Boolean).join("&&") || (undefined as never);
  inner.conditionalFormattings = inner.conditionalFormattings.flatMap((c) => {
    const ref = moved(c.ref);
    return ref ? [{ ...c, ref }] : [];
  });
  // Validations are kept by cell address.
  const checks = inner.dataValidations.model;
  inner.dataValidations.model = Object.fromEntries(Object.entries(checks).flatMap(([address, v]) => {
    const range = address.startsWith("range:");
    const to = moved(range ? address.slice(6) : address);
    return to ? [[range ? `range:${to}` : to, v]] : [];
  }));
  for (const t of tables) {
    const to = moved(t.was);
    if (!to) {
      delete inner.tables[t.model.name];
      continue;
    }
    if (kind === "col") {
      // Its columns are the sheet's: those inserted or removed inside it.
      const first = t.box.left;
      if (by < 0) t.model.columns = t.model.columns.filter((_, i) => first + i < at || first + i > at - by - 1);
      else if (at > first && at <= t.box.right) t.model.columns.splice(at - first, 0, ...Array.from({ length: by }, () => ({ name: "" })));
    }
    t.model.tableRef = to;
    if (t.model.autoFilterRef) t.model.autoFilterRef = moved(t.model.autoFilterRef) ?? to;
  }
  eachFormula(book, (f, on) => follow(f, step, on));
  return step;
}

/** Every formula rewritten (results kept until Excel computes again when nothing changed in it). */
function eachFormula(book: ExcelJS.Workbook, change: (formula: string, sheet: string) => string) {
  for (const ws of book.worksheets)
    ws.eachRow({ includeEmpty: false }, (r) =>
      r.eachCell({ includeEmpty: false }, (cell) => {
        const v = cell.value as ExcelJS.CellFormulaValue;
        if (!v || typeof v !== "object" || !("formula" in v) || !v.formula) return;
        const f = change(v.formula, ws.name);
        if (f !== v.formula) cell.value = { formula: f } as ExcelJS.CellFormulaValue;
      }),
    );
}

type TableModel = { name: string; tableRef?: string; autoFilterRef?: string; headerRow?: boolean; columns: { name: string }[] };
const tablesOf = (ws: ExcelJS.Worksheet) =>
  Object.values((ws as unknown as { tables: Record<string, { table?: TableModel }> }).tables ?? {}).flatMap((t) => {
    const model = t.table;
    return model?.tableRef ? [{ model, box: boxOf(ws, model.tableRef) }] : [];
  });

/** A table's column names are its header cells (Excel repairs the file otherwise). */
function syncTables(ws: ExcelJS.Worksheet) {
  for (const { model, box } of tablesOf(ws)) {
    if (model.headerRow === false) continue;
    const used = new Set<string>();
    model.columns.forEach((c, i) => {
      const cell = ws.getCell(box.top, box.left + i);
      let name = cellText(cell.value, false).trim() || `Column${i + 1}`;
      for (let n = 2; used.has(name.toLowerCase()); n++) name = `${name.replace(/ \d+$/, "")} ${n}`;
      used.add(name.toLowerCase());
      if (cell.value !== name) cell.value = name;
      c.name = name;
    });
  }
}

export type Op =
  | { op: "set"; sheet?: string; cell: string; values: unknown[][] }
  | { op: "fill_formula"; sheet?: string; range: string; formula: string }
  | { op: "clear"; sheet?: string; range: string; what?: "values" | "formats" | "all" }
  | { op: "style"; sheet?: string; range: string; style: Style }
  | { op: "column_width"; sheet?: string; columns: string; width?: number; auto?: boolean }
  | { op: "row_height"; sheet?: string; rows: string; height: number }
  | { op: "insert_rows" | "delete_rows" | "insert_columns" | "delete_columns"; sheet?: string; at: number | string; count?: number }
  | { op: "merge" | "unmerge"; sheet?: string; range: string }
  | { op: "freeze"; sheet?: string; rows?: number; columns?: number }
  | { op: "filter"; sheet?: string; range: string | null }
  | { op: "add_sheet"; name: string; copy_of?: string; position?: number }
  | { op: "rename_sheet"; sheet: string; name: string }
  | { op: "delete_sheet"; sheet: string }
  | { op: "sheet"; sheet: string; hidden?: boolean; tab_color?: string | null; position?: number; gridlines?: boolean; zoom?: number }
  | { op: "hide"; sheet?: string; rows?: string; columns?: string; hidden?: boolean }
  | { op: "conditional_format"; sheet?: string; range: string; rule: { type: "cell" | "formula" | "color_scale" | "data_bar" | "top" | "bottom" | "text"; operator?: "greaterThan" | "lessThan" | "between" | "equal" | "notEqual" | "greaterThanOrEqual" | "lessThanOrEqual"; values?: (string | number)[]; formula?: string; text?: string; count?: number; percent?: boolean; colors?: string[]; style?: Style } }
  | { op: "validation"; sheet?: string; range: string; list?: string[]; source?: string; type?: "whole" | "decimal" | "date" | "textLength"; operator?: string; values?: (string | number)[]; message?: string }
  | { op: "sort"; sheet?: string; range: string; by: string; descending?: boolean }
  | { op: "copy"; sheet?: string; from: string; to: string; formats_only?: boolean }
  | { op: "replace"; sheet?: string; range?: string; find: string; with: string; formulas?: boolean }
  | { op: "name"; name: string; range: string | null }
  | { op: "comment"; sheet?: string; cell: string; text: string | null }
  | { op: "link"; sheet?: string; cell: string; url: string; text?: string };

const lineNumber = (v: number | string) => (typeof v === "number" ? v : /^\d+$/.test(v) ? Number(v) : colNumber(v));

/** Applies the operations in order on the workbook (in memory); throws at the first that cannot be done. */
export function applyOps(book: ExcelJS.Workbook, ops: Op[], steps: Step[] = []) {
  const done: string[] = [];
  for (const [i, o] of ops.entries()) {
    try {
      done.push(applyOne(book, o, steps));
    } catch (e) {
      throw new Error(`Operation ${i + 1} (${o.op}): ${e instanceof Error ? e.message : String(e)}${i ? ` (nothing was saved; ${i} operation(s) before it were fine)` : " (nothing was saved)"}`);
    }
  }
  return done;
}

function applyOne(book: ExcelJS.Workbook, o: Op, steps: Step[]): string {
  const at = (ref: string) => target(book, "sheet" in o ? o.sheet : undefined, ref);
  switch (o.op) {
    case "set": {
      const { ws, box } = at(o.cell);
      o.values.forEach((line, r) => (Array.isArray(line) ? line : [line]).forEach((v, c) => void (ws.getCell(box.top + r, box.left + c).value = valueOf(v))));
      const w = Math.max(1, ...o.values.map((l) => (Array.isArray(l) ? l.length : 1)));
      return `set ${refOf({ top: box.top, left: box.left, bottom: box.top + o.values.length - 1, right: box.left + w - 1 })}`;
    }
    case "fill_formula": {
      const { ws, box } = at(o.range);
      const f = o.formula.replace(/^=/, "");
      // The formula as written for the first cell, moved like Excel's fill (relative references shift).
      for (let r = box.top; r <= box.bottom; r++)
        for (let c = box.left; c <= box.right; c++)
          ws.getCell(r, c).value = { formula: f.replace(/(?<![A-Za-z_!'.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (_, d1: string, col: string, d2: string, row: string) => `${d1}${d1 ? col : colName(colNumber(col) + c - box.left)}${d2}${d2 ? row : Number(row) + r - box.top}`) } as ExcelJS.CellFormulaValue;
      return `formula in ${refOf(box)}`;
    }
    case "clear": {
      const { ws, box } = at(o.range);
      eachCell(ws, box, (cell) => {
        if (o.what !== "formats") cell.value = null;
        if (o.what === "formats" || o.what === "all") cell.style = {};
      });
      return `cleared ${refOf(box)}`;
    }
    case "style": {
      const { ws, box } = at(o.range);
      applyStyle(ws, box, o.style);
      return `styled ${refOf(box)}`;
    }
    case "column_width": {
      const ws = sheetOf(book, o.sheet);
      const [a, b] = o.columns.toUpperCase().split(":");
      for (let c = colNumber(a); c <= colNumber(b ?? a); c++) {
        const col = ws.getColumn(c);
        if (o.auto) {
          let w = 8;
          col.eachCell({ includeEmpty: false }, (cell) => void (w = Math.max(w, Math.min(60, cellText(cell.value, false).length * 1.1 + 2))));
          col.width = Math.round(w);
        } else col.width = o.width;
      }
      return `width of ${o.columns}`;
    }
    case "row_height": {
      const ws = sheetOf(book, o.sheet);
      const [a, b] = o.rows.split(":").map(Number);
      for (let r = a; r <= (b || a); r++) ws.getRow(r).height = o.height;
      return `height of rows ${o.rows}`;
    }
    case "insert_rows":
    case "delete_rows": {
      const ws = sheetOf(book, o.sheet);
      const n = o.count ?? 1, start = lineNumber(o.at);
      steps.push(restructure(book, ws, "row", start, o.op === "insert_rows" ? n : -n));
      return `${o.op === "insert_rows" ? "inserted" : "removed"} ${n} row(s) at ${start}`;
    }
    case "insert_columns":
    case "delete_columns": {
      const ws = sheetOf(book, o.sheet);
      const n = o.count ?? 1, start = lineNumber(o.at);
      steps.push(restructure(book, ws, "col", start, o.op === "insert_columns" ? n : -n));
      return `${o.op === "insert_columns" ? "inserted" : "removed"} ${n} column(s) at ${colName(start)}`;
    }
    case "merge":
    case "unmerge": {
      const { ws, box } = at(o.range);
      if (o.op === "merge") ws.mergeCells(box.top, box.left, box.bottom, box.right);
      else ws.unMergeCells(box.top, box.left, box.bottom, box.right);
      return `${o.op}d ${refOf(box)}`;
    }
    case "freeze": {
      const ws = sheetOf(book, o.sheet);
      ws.views = o.rows || o.columns ? [{ state: "frozen", xSplit: o.columns ?? 0, ySplit: o.rows ?? 0 }] : [{ state: "normal" }];
      return `frozen ${o.rows ?? 0} row(s), ${o.columns ?? 0} column(s)`;
    }
    case "filter": {
      const ws = sheetOf(book, o.sheet);
      ws.autoFilter = o.range ? refOf(boxOf(ws, o.range)) : (undefined as never);
      return o.range ? `filter on ${o.range}` : "filter removed";
    }
    case "add_sheet": {
      if (book.worksheets.some((w) => w.name.toLowerCase() === o.name.toLowerCase())) throw new Error(`A sheet "${o.name}" exists already.`);
      const ws = book.addWorksheet(o.name);
      if (o.copy_of) {
        const from = sheetOf(book, o.copy_of);
        const model = structuredClone({ ...from.model, name: o.name, id: ws.id }) as ExcelJS.WorksheetModel;
        ws.model = model;
      }
      if (o.position) moveSheet(book, ws, o.position);
      return `sheet "${o.name}" added${o.copy_of ? ` (copy of "${o.copy_of}")` : ""}`;
    }
    case "rename_sheet": {
      const ws = sheetOf(book, o.sheet);
      const old = ws.name;
      const step: Step = { kind: "rename", from: old, to: o.name };
      ownFormulas(book);
      ws.name = o.name;
      eachFormula(book, (f) => follow(f, step));
      steps.push(step);
      return `sheet "${old}" renamed "${o.name}"`;
    }
    case "delete_sheet": {
      const ws = sheetOf(book, o.sheet);
      if (book.worksheets.length === 1) throw new Error("A workbook keeps at least one sheet.");
      const step: Step = { kind: "delete", sheet: ws.name };
      ownFormulas(book);
      book.removeWorksheet(ws.id);
      eachFormula(book, (f) => follow(f, step));
      steps.push(step);
      return `sheet "${o.sheet}" removed`;
    }
    case "sheet": {
      const ws = sheetOf(book, o.sheet);
      if (o.hidden !== undefined) ws.state = o.hidden ? "hidden" : "visible";
      if (o.tab_color !== undefined) ws.properties.tabColor = o.tab_color ? color(o.tab_color) : (undefined as never);
      if (o.gridlines !== undefined || o.zoom !== undefined) ws.views = [{ ...(ws.views?.[0] ?? {}), ...(o.gridlines !== undefined && { showGridLines: o.gridlines }), ...(o.zoom && { zoomScale: o.zoom }) } as ExcelJS.WorksheetView];
      if (o.position) moveSheet(book, ws, o.position);
      return `sheet "${ws.name}" set`;
    }
    case "hide": {
      const ws = sheetOf(book, o.sheet);
      const hidden = o.hidden ?? true;
      if (o.rows) {
        const [a, b] = o.rows.split(":").map(Number);
        for (let r = a; r <= (b || a); r++) ws.getRow(r).hidden = hidden;
      }
      if (o.columns) {
        const [a, b] = o.columns.toUpperCase().split(":");
        for (let c = colNumber(a); c <= colNumber(b ?? a); c++) ws.getColumn(c).hidden = hidden;
      }
      return `${hidden ? "hidden" : "shown"} ${[o.rows && `rows ${o.rows}`, o.columns && `columns ${o.columns}`].filter(Boolean).join(", ")}`;
    }
    case "conditional_format": {
      const { ws, box } = at(o.range);
      const ref = refOf(box);
      const r = o.rule;
      const style = r.style ? styleOf(r.style) : { fill: { type: "pattern", pattern: "solid", bgColor: color("#FFC7CE") }, font: { color: color("#9C0006") } };
      const rule: any =
        r.type === "cell" ? { type: "cellIs", operator: r.operator ?? "greaterThan", formulae: (r.values ?? []).map(String), style }
        : r.type === "formula" ? { type: "expression", formulae: [String(r.formula ?? "").replace(/^=/, "")], style }
        : r.type === "text" ? { type: "containsText", operator: "containsText", text: r.text ?? "", style }
        : r.type === "top" || r.type === "bottom" ? { type: "top10", rank: r.count ?? 10, percent: !!r.percent, bottom: r.type === "bottom", style }
        : r.type === "color_scale" ? { type: "colorScale", cfvo: (r.colors ?? ["#F8696B", "#FFEB84", "#63BE7B"]).map((_, k, all) => ({ type: k === 0 ? "min" : k === all.length - 1 ? "max" : "percentile", value: k === 0 || k === all.length - 1 ? undefined : 50 })), color: (r.colors ?? ["#F8696B", "#FFEB84", "#63BE7B"]).map(color) }
        : { type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }], color: color(r.colors?.[0] ?? "#638EC6"), gradient: true };
      ws.addConditionalFormatting({ ref, rules: [{ priority: 1, ...rule }] });
      return `conditional format on ${ref}`;
    }
    case "validation": {
      const { ws, box } = at(o.range);
      const v: ExcelJS.DataValidation = o.list || o.source
        ? { type: "list", allowBlank: true, formulae: [o.source ? o.source.replace(/^=/, "") : `"${o.list!.join(",")}"`], showErrorMessage: true, error: o.message }
        : { type: o.type ?? "decimal", operator: (o.operator ?? "between") as ExcelJS.DataValidationOperator, allowBlank: true, formulae: (o.values ?? []) as never, showErrorMessage: true, error: o.message };
      eachCell(ws, box, (cell) => void (cell.dataValidation = v));
      return `validation on ${refOf(box)}`;
    }
    case "sort": {
      const { ws, box } = at(o.range);
      const by = colNumber(o.by) - box.left;
      if (by < 0 || by > box.right - box.left) throw new Error(`Column ${o.by} is not in ${refOf(box)}.`);
      const lines = Array.from({ length: box.bottom - box.top + 1 }, (_, r) => Array.from({ length: box.right - box.left + 1 }, (_, c) => {
        const cell = ws.getCell(box.top + r, box.left + c);
        return { value: cell.value, style: structuredClone(cell.style) };
      }));
      const key = (v: ExcelJS.CellValue) => { const t = cellText(v, false); const n = Number(t); return t === "" ? undefined : Number.isNaN(n) ? t.toLowerCase() : n; };
      lines.sort((a, b) => {
        const x = key(a[by].value), y = key(b[by].value);
        if (x === undefined || y === undefined) return x === undefined ? (y === undefined ? 0 : 1) : -1;
        const d = typeof x === "number" && typeof y === "number" ? x - y : String(x).localeCompare(String(y));
        return o.descending ? -d : d;
      });
      lines.forEach((line, r) => line.forEach((x, c) => {
        const cell = ws.getCell(box.top + r, box.left + c);
        cell.value = x.value;
        cell.style = x.style;
      }));
      return `sorted ${refOf(box)} by ${o.by}${o.descending ? " (descending)" : ""}`;
    }
    case "copy": {
      const { ws, box } = at(o.from);
      const to = at(o.to);
      for (let r = 0; r <= box.bottom - box.top; r++)
        for (let c = 0; c <= box.right - box.left; c++) {
          const src = ws.getCell(box.top + r, box.left + c);
          const dst = to.ws.getCell(to.box.top + r, to.box.left + c);
          if (!o.formats_only) dst.value = typeof src.value === "object" && src.value && "formula" in src.value ? ({ formula: (src.value as ExcelJS.CellFormulaValue).formula } as ExcelJS.CellFormulaValue) : src.value;
          dst.style = structuredClone(src.style);
        }
      return `copied ${refOf(box)} to ${o.to}`;
    }
    case "replace": {
      let n = 0;
      for (const ws of o.sheet || o.range?.includes("!") ? [o.range ? at(o.range).ws : sheetOf(book, o.sheet)] : book.worksheets) {
        const b = o.range ? at(o.range).box : usedBox(ws);
        if (!b) continue;
        eachCell(ws, b, (cell) => {
          const v = cell.value;
          if (typeof v === "string" && v.includes(o.find)) (cell.value = v.split(o.find).join(o.with), n++);
          else if (o.formulas && v && typeof v === "object" && "formula" in v && (v as ExcelJS.CellFormulaValue).formula.includes(o.find)) (cell.value = { formula: (v as ExcelJS.CellFormulaValue).formula.split(o.find).join(o.with) } as ExcelJS.CellFormulaValue, n++);
        });
      }
      return `${n} cell(s) replaced`;
    }
    case "name": {
      const names = book.definedNames as unknown as { remove: (loc: string, name: string) => void; add: (loc: string, name: string) => void; model: { name: string; ranges: string[] }[] };
      for (const d of names.model.filter((x) => x.name === o.name)) for (const r of d.ranges) names.remove(r, o.name);
      if (o.range) names.add(o.range.includes("!") ? o.range : `'${book.worksheets[0].name}'!${o.range}`, o.name);
      return o.range ? `name ${o.name} = ${o.range}` : `name ${o.name} removed`;
    }
    case "comment": {
      const { ws, box } = at(o.cell);
      ws.getCell(box.top, box.left).note = (o.text ?? undefined) as never;
      return `note on ${refOf(box)}`;
    }
    case "link": {
      const { ws, box } = at(o.cell);
      ws.getCell(box.top, box.left).value = { text: o.text ?? o.url, hyperlink: o.url } as ExcelJS.CellHyperlinkValue;
      return `link in ${refOf(box)}`;
    }
  }
  throw new Error(`Unknown operation ${(o as { op: string }).op}`);
}

function styleOf(s: Style): Partial<ExcelJS.Style> {
  return {
    ...(s.fill && { fill: { type: "pattern", pattern: "solid", bgColor: color(s.fill), fgColor: color(s.fill) } as ExcelJS.Fill }),
    ...([s.bold, s.italic, s.color].some((x) => x !== undefined) && { font: { ...(s.bold !== undefined && { bold: s.bold }), ...(s.italic !== undefined && { italic: s.italic }), ...(s.color && { color: color(s.color) }) } }),
    ...(s.number_format && { numFmt: s.number_format }),
  };
}

/** A sheet put at a place (1 = first). */
function moveSheet(book: ExcelJS.Workbook, ws: ExcelJS.Worksheet, position: number) {
  const order = book.worksheets.filter((w) => w !== ws);
  order.splice(Math.max(0, Math.min(order.length, position - 1)), 0, ws);
  order.forEach((w, i) => void ((w as unknown as { orderNo: number }).orderNo = i + 1));
}

/* ------------------------------------------ The screen's view ------------------------------------------ */

export type SheetView = {
  name: string;
  sheets: { name: string; hidden: boolean; color?: string }[];
  rows: { n: number; height?: number; cells: ({ v: string; s?: Record<string, string | number>; span?: [number, number] } | null)[] }[];
  columns: { name: string; width: number }[];
  frozen?: { rows: number; columns: number };
  /** The first row and column of this page, and what the sheet holds in all. */
  at: { row: number; column: number };
  total: { rows: number; columns: number };
};

/** Rows and columns of a sheet given at once. */
export const SHEET_PAGE = { rows: 300, columns: 40 };

/** A number as its format shows it (enough for a look: decimals, thousands, %, dates). */
function shown(cell: ExcelJS.Cell) {
  const raw = cell.value;
  const v = raw && typeof raw === "object" && "formula" in raw ? (raw as ExcelJS.CellFormulaValue).result : raw && typeof raw === "object" && "sharedFormula" in raw ? (raw as ExcelJS.CellSharedFormulaValue).result : raw;
  if ((v === undefined || v === null) && raw && typeof raw === "object" && ("formula" in raw || "sharedFormula" in raw)) return `=${(raw as ExcelJS.CellFormulaValue).formula ?? (raw as ExcelJS.CellSharedFormulaValue).sharedFormula}`;
  const fmt = cell.numFmt ?? "";
  if (v instanceof Date) return /h|s/.test(fmt) ? v.toISOString().slice(0, 16).replace("T", " ") : v.toISOString().slice(0, 10);
  if (typeof v === "number") {
    const code = fmt.split(";")[0];
    const number = code.match(/[#0,.]+/)?.[0];
    const percent = code.includes("%");
    const decimals = number ? (number.split(".")[1]?.replace(/[^0]/g, "").length ?? 0) : Number.isInteger(v) ? 0 : 2;
    const text = (percent ? v * 100 : v).toLocaleString("en-US", { minimumFractionDigits: number ? decimals : 0, maximumFractionDigits: decimals, useGrouping: !number || number.includes(",") });
    return number ? `${code.split(number)[0].replace(/["\\]|\[.*?\]/g, "")}${text}${(code.split(number)[1] ?? "").replace(/["\\_)(*]|\[.*?\]/g, "")}` : text;
  }
  return cellText(v as ExcelJS.CellValue, false);
}

const css = (c?: Partial<ExcelJS.Color>) => (c?.argb ? `#${c.argb.slice(-6)}` : undefined);

/**
 * A page of a sheet as the screen draws it (values as shown, the main formats, merges): the rows from `row`, the columns
 * from `column`, the frozen ones first (a table's header stays on each page).
 */
export function sheetView(book: ExcelJS.Workbook, name?: string, from: { row?: number; column?: number } = {}): SheetView {
  const ws = sheetOf(book, name);
  const used = usedBox(ws);
  const total = { rows: used?.bottom ?? 0, columns: used?.right ?? 0 };
  const pageStart = (at: number | undefined, count: number, size: number) => {
    const n = Math.min(Math.max(1, Math.floor(at || 1)), Math.max(1, count)) - 1;
    return n - (n % size) + 1;
  };
  const row = pageStart(from.row, total.rows, SHEET_PAGE.rows);
  const column = pageStart(from.column, total.columns, SHEET_PAGE.columns);
  const view = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
  const frozen = { rows: view?.state === "frozen" ? Math.min(view.ySplit ?? 0, 20) : 0, columns: view?.state === "frozen" ? Math.min(view.xSplit ?? 0, 10) : 0 };
  const spans = (at: number, held: number, end: number): [number, number][] => [...(at > 1 && held ? [[1, held] as [number, number]] : []), [at, end]];
  const rowSpans = spans(row, frozen.rows, Math.min(Math.max(total.rows, 30), row + SHEET_PAGE.rows - 1));
  const colSpans = spans(column, frozen.columns, Math.min(Math.max(total.columns, 12), column + SHEET_PAGE.columns - 1));
  const range = (list: [number, number][]) => list.flatMap(([a, b]) => Array.from({ length: b - a + 1 }, (_, i) => a + i));
  const colNumbers = range(colSpans).filter((c) => !ws.getColumn(c).hidden);
  // A merge cut by the page keeps the part of it that is there.
  const merges = Object.values((ws as unknown as { _merges: Record<string, { model: { top: number; left: number; bottom: number; right: number } }> })._merges ?? {})
    .map((m) => m.model)
    .flatMap((m) => rowSpans.flatMap(([r1, r2]) => colSpans.map(([c1, c2]) => ({ top: Math.max(m.top, r1), bottom: Math.min(m.bottom, r2), left: Math.max(m.left, c1), right: Math.min(m.right, c2) }))))
    .filter((m) => m.top <= m.bottom && m.left <= m.right);
  const inside = new Set<string>();
  for (const m of merges) for (let r = m.top; r <= m.bottom; r++) for (let c = m.left; c <= m.right; c++) if (r !== m.top || c !== m.left) inside.add(`${r}:${c}`);
  const rows: SheetView["rows"] = [];
  for (const r of range(rowSpans)) {
    const rowObj = ws.getRow(r);
    if (rowObj.hidden) continue;
    const cells: SheetView["rows"][number]["cells"] = [];
    for (const c of colNumbers) {
      if (inside.has(`${r}:${c}`)) {
        cells.push(null);
        continue;
      }
      const cell = ws.getCell(r, c);
      const st = cell.style ?? {};
      const s: Record<string, string | number> = {};
      const fill = st.fill as ExcelJS.FillPattern | undefined;
      if (fill?.type === "pattern" && fill.pattern === "solid" && css(fill.fgColor)) s.background = css(fill.fgColor)!;
      if (st.font?.bold) s.fontWeight = 700;
      if (st.font?.italic) s.fontStyle = "italic";
      if (st.font?.color && css(st.font.color)) s.color = css(st.font.color)!;
      if (st.font?.size && st.font.size !== 11) s.fontSize = Math.round(st.font.size * 1.2);
      const v = shown(cell);
      const numeric = typeof cell.value === "number" || (cell.value && typeof cell.value === "object" && "result" in cell.value && typeof (cell.value as ExcelJS.CellFormulaValue).result === "number");
      if (st.alignment?.horizontal) s.textAlign = st.alignment.horizontal === "centerContinuous" ? "center" : st.alignment.horizontal;
      else if (numeric) s.textAlign = "right";
      if (st.alignment?.wrapText) s.whiteSpace = "normal";
      if (st.border?.bottom?.style) s.borderBottom = `${st.border.bottom.style === "thick" || st.border.bottom.style === "medium" ? 2 : 1}px solid ${css(st.border.bottom.color) ?? "#000"}`;
      if (st.border?.right?.style) s.borderRight = `1px solid ${css(st.border.right.color) ?? "#000"}`;
      const m = merges.find((x) => x.top === r && x.left === c);
      cells.push(v || Object.keys(s).length || m ? { v, ...(Object.keys(s).length && { s }), ...(m && { span: [m.bottom - m.top + 1, m.right - m.left + 1] as [number, number] }) } : { v: "" });
    }
    rows.push({ n: r, ...(rowObj.height && { height: Math.round(rowObj.height * 1.33) }), cells });
  }
  return {
    name: ws.name,
    sheets: book.worksheets.map((w) => ({ name: w.name, hidden: w.state !== "visible", color: css(w.properties.tabColor as ExcelJS.Color | undefined) })),
    rows,
    columns: colNumbers.map((c) => ({ name: colName(c), width: Math.round((ws.getColumn(c).width ?? 9) * 7 + 5) })),
    ...(view?.state === "frozen" && { frozen }),
    at: { row, column },
    total,
  };
}
