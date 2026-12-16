/**
 * An analysis as an Excel workbook that stays connected: one sheet per table, laid out as the screen shows it. On a
 * semantic model, the cells are CUBE formulas on Power BI ("Analyze in Excel" connection put in the file: it works on
 * Pro): CUBEMEMBER for each row's members, CUBEVALUE for each measure, the filters as CUBESET cells — with the values
 * already computed, so the file reads right before it is refreshed. Values Excel cannot ask the model (an aggregated
 * column, a DAX expression) are written as values. On uploaded data, the raw rows go in a sheet and the table's cells are
 * SUMIFS / COUNTIFS / AVERAGEIFS / MINIFS / MAXIFS over it. Number formats and conditional formats as on screen.
 */
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { accessToken } from "../ms/auth";
import { row, rows, sqlite } from "../db";
import { tableData, tableRows, valueDax, type FormatRow, type TableData } from "./compute";

/** A model's connection name in the workbook (CUBE formulas name it). */
export const connectionName = (model: { name: string }) => `PBI ${model.name.replace(/["<>&]/g, "").slice(0, 60)}`;
const xml = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

async function tenant() {
  try {
    return JSON.parse(Buffer.from((await accessToken("powerbi")).split(".")[1], "base64url").toString()).tid as string;
  } catch {
    return "common";
  }
}

const connectionString = (datasetId: string, tid: string) =>
  [
    "Provider=MSOLAP.8",
    "Integrated Security=ClaimsToken",
    "Persist Security Info=True",
    `Initial Catalog=sobe_wowvirtualserver-${datasetId}`,
    "Data Source=pbiazure://api.powerbi.com",
    "MDX Compatibility=1",
    "Safety Options=2",
    "MDX Missing Member Mode=Error",
    `Identity Provider=https://login.microsoftonline.com/common, https://analysis.windows.net/powerbi/api, ${tid}`,
    "Update Isolation Level=2",
  ].join(";");

/** The connections to the models put in the file (Excel's own format for "Analyze in Excel"). */
async function withConnections(data: Uint8Array, models: { id: string; name: string }[]) {
  if (!models.length) return data;
  const zip = await JSZip.loadAsync(data);
  const tid = await tenant();
  const list = models.map((m, i) => `<connection id="${i + 1}" keepAlive="1" name="${xml(connectionName(m))}" type="5" refreshedVersion="8" background="1"><dbPr connection="${xml(connectionString(m.id, tid))}" command="Model" commandType="1"/><olapPr sendLocale="1" rowDrillCount="1000"/></connection>`).join("");
  zip.file("xl/connections.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${list}</connections>`);
  const rels = await zip.file("xl/_rels/workbook.xml.rels")!.async("string");
  zip.file("xl/_rels/workbook.xml.rels", rels.replace("</Relationships>", `<Relationship Id="rIdConnections" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/></Relationships>`));
  const types = await zip.file("[Content_Types].xml")!.async("string");
  zip.file("[Content_Types].xml", types.replace("</Types>", `<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>`));
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

const str = (s: string) => `"${s.replace(/"/g, '""')}"`;
/** An MDX member of a model column: [Table].[Column].&[key]. */
const member = (column: string, value: unknown) => {
  const m = column.trim().replace(/^(\w+)\[/, "'$1'[").match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
  if (!m) return undefined;
  const key = value instanceof Date ? value.toISOString().slice(0, 19) : typeof value === "string" && /^\d{4}-\d{2}-\d{2}T/.test(value) ? value.slice(0, 19) : String(value ?? "");
  return `[${m[1].replace(/''/g, "'")}].[${m[2]}].&[${key.replace(/]/g, "]]")}]`;
};
const measureOf = (e: string) => e.trim().match(/^\[([^\]]+)\]$/)?.[1];
const sheetName = (name: string, used: Set<string>) => {
  let n = name.replace(/[\\/?*[\]:]/g, " ").slice(0, 31).trim() || "Table";
  for (let i = 2; used.has(n.toLowerCase()); i++) n = `${n.slice(0, 28)} ${i}`;
  used.add(n.toLowerCase());
  return n;
};
const argb = (c: string) => `FF${c.replace("#", "").toUpperCase().padStart(6, "0").slice(-6)}`;
const colLetter = (n: number) => {
  let s = "";
  for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

function conditional(ws: ExcelJS.Worksheet, ref: string, f: FormatRow) {
  const style: any = { font: { ...(f.font_color ? { color: { argb: argb(f.font_color) } } : {}), ...(f.bold ? { bold: true } : {}) }, fill: f.fill ? { type: "pattern", pattern: "solid", bgColor: { argb: argb(f.fill) } } : undefined };
  const rule: any =
    f.rule === "color_scale"
      ? { type: "colorScale", cfvo: [{ type: "min" }, { type: "max" }], color: [{ argb: argb(f.value1 ?? "#F8696B") }, { argb: argb(f.value2 ?? "#63BE7B") }] }
      : f.rule === "data_bar"
        ? { type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: argb(f.fill ?? "#638EC6") } }
        : f.rule === "text"
          ? { type: "containsText", operator: "containsText", text: f.value1 ?? "", style }
          : { type: "cellIs", operator: { greater: "greaterThan", less: "lessThan", between: "between", equal: "equal" }[f.rule] ?? "greaterThan", formulae: [f.value1 ?? "0", ...(f.rule === "between" ? [f.value2 ?? "0"] : [])], style };
  ws.addConditionalFormatting({ ref, rules: [{ priority: 1, ...rule }] });
}

/** Writes one table in its sheet: title, filters, header, rows (formulas with their values), total. */
function writeTable(book: ExcelJS.Workbook, ws: ExcelJS.Worksheet, d: TableData, t: ReturnType<typeof tableRows>, ctx: { connection?: string; rawSheet?: string; rawColumns?: string[] }) {
  ws.getCell("A1").value = d.table.name;
  ws.getCell("A1").font = { bold: true, size: 14 };
  let r = 2;
  // Filters: a CUBESET per filter (the CUBEVALUEs take them), written above the table.
  const filterCells: string[] = [];
  if (ctx.connection)
    for (const f of t.filters) {
      const vals = (() => {
        try {
          return JSON.parse(f.values ?? "[]") as unknown[];
        } catch {
          return [];
        }
      })();
      const members = f.operator === "in" ? vals.map((v) => member(f.field, v)).filter(Boolean) : [];
      ws.getCell(r, 1).value = `${f.field} ${f.operator} ${vals.join(", ")}`;
      if (members.length) {
        ws.getCell(r, 2).value = { formula: `CUBESET(${str(ctx.connection)},${str(`{${members.join(",")}}`)},${str(vals.join(", "))})`, result: vals.join(", ") } as ExcelJS.CellFormulaValue;
        filterCells.push(`$B$${r}`);
      }
      r++;
    }
  else for (const f of t.filters) ws.getCell(r++, 1).value = `${f.field} ${f.operator} ${f.values ?? ""}`;
  r++;
  const header = r;
  d.columns.forEach((c, i) => {
    const cell = ws.getCell(header, i + 1);
    cell.value = c.name;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF203247" } };
    ws.getColumn(i + 1).width = c.width ?? Math.min(40, Math.max(10, c.name.length + 4));
    if (c.format) ws.getColumn(i + 1).numFmt = c.format;
  });
  const cols = t.table.query ? [] : t.columns;
  const groups = cols.map((c, i) => ({ c, i })).filter((x) => x.c.kind === "group");
  d.rows.forEach((values, k) => {
    const rr = header + 1 + k;
    values.forEach((v, i) => {
      const c = cols[i];
      const cell = ws.getCell(rr, i + 1);
      const result = v as ExcelJS.CellValue;
      if (c && ctx.connection && c.kind === "group" && member(c.expression, v)) {
        cell.value = { formula: `CUBEMEMBER(${str(ctx.connection)},${str(member(c.expression, v)!)})`, result } as ExcelJS.CellFormulaValue;
      } else if (c && ctx.connection && c.kind === "value" && measureOf(c.expression)) {
        const refs = [...groups.map((g) => `$${colLetter(g.i)}${rr}`), ...filterCells];
        cell.value = { formula: `CUBEVALUE(${str(ctx.connection)},${[...refs, str(`[Measures].[${measureOf(c.expression)}]`)].join(",")})`, result } as ExcelJS.CellFormulaValue;
      } else if (c && ctx.rawSheet && c.kind === "value") {
        const f = rawFormula(c.expression, groups.map((g) => ({ column: g.c.expression, ref: `$${colLetter(g.i)}${rr}` })), ctx);
        cell.value = f ? ({ formula: f, result } as ExcelJS.CellFormulaValue) : result;
      } else cell.value = result;
    });
  });
  const last = header + d.rows.length;
  if (d.total) {
    const rr = last + 1;
    d.total.forEach((v, i) => {
      const cell = ws.getCell(rr, i + 1);
      const c = cols[i];
      if (c && ctx.connection && c.kind === "value" && measureOf(c.expression)) cell.value = { formula: `CUBEVALUE(${str(ctx.connection)},${[...filterCells, str(`[Measures].[${measureOf(c.expression)}]`)].join(",")})`, result: v as ExcelJS.CellValue } as ExcelJS.CellFormulaValue;
      else cell.value = v as ExcelJS.CellValue;
      cell.font = { bold: true };
      cell.border = { top: { style: "thin" } };
    });
  }
  for (const f of d.formats) {
    const i = d.columns.findIndex((c) => c.name.toLowerCase() === f.column_name.toLowerCase());
    if (i >= 0 && d.rows.length) conditional(ws, `${colLetter(i)}${header + 1}:${colLetter(i)}${last}`, f);
  }
  ws.views = [{ state: "frozen", ySplit: header }];
  void book;
}

/** SUMIFS-like formula of a raw aggregate (sum("Amount"), count(*), avg(...), min, max) over the raw sheet. */
function rawFormula(expression: string, groups: { column: string; ref: string }[], ctx: { rawSheet?: string; rawColumns?: string[] }) {
  const m = expression.trim().match(/^(sum|count|avg|average|min|max)\s*\(\s*(\*|"?[^")]+"?)\s*\)$/i);
  if (!m || !ctx.rawSheet || !ctx.rawColumns) return undefined;
  const range = (name: string) => {
    const i = ctx.rawColumns!.indexOf(name.replace(/^"|"$/g, ""));
    return i < 0 ? undefined : `'${ctx.rawSheet}'!$${colLetter(i)}:$${colLetter(i)}`;
  };
  const criteria = groups.map((g) => [range(g.column), g.ref]);
  if (criteria.some(([x]) => !x)) return undefined;
  const crit = criteria.map(([a, b]) => `${a},${b}`).join(",");
  const fn = m[1].toLowerCase();
  if (fn === "count") return groups.length ? `COUNTIFS(${crit})` : undefined;
  const target = range(m[2]);
  if (!target) return undefined;
  const name = { sum: "SUMIFS", avg: "AVERAGEIFS", average: "AVERAGEIFS", min: "MINIFS", max: "MAXIFS" }[fn]!;
  return groups.length ? `${name}(${target},${crit})` : `${name.replace(/IFS$/, "")}(${target})`;
}

/** The analysis's workbook. */
export async function analysisXlsx(analysisId: number): Promise<Uint8Array> {
  const analysis = row<{ title: string }>("SELECT title FROM analysis WHERE id = ?", analysisId);
  if (!analysis) throw new Error(`No analysis ${analysisId}`);
  const tables = rows<{ id: number }>("SELECT id FROM analysis_table WHERE analysis_id = ? ORDER BY position, id", analysisId);
  const book = new ExcelJS.Workbook();
  book.creator = "Assistant";
  const used = new Set<string>();
  const models = new Map<number, { id: string; name: string }>();
  const rawSheets = new Map<number, { name: string; columns: string[] }>();
  for (const { id } of tables) {
    const t = tableRows(id);
    const d = await tableData(id);
    const ws = book.addWorksheet(sheetName(t.table.name, used));
    let ctx: Parameters<typeof writeTable>[4] = {};
    if (t.source?.type === "semantic_model" && t.source.dataset_id) {
      const ds = row<{ pbi_id: string; name: string }>("SELECT pbi_id, name FROM dataset WHERE id = ?", t.source.dataset_id)!;
      models.set(t.source.dataset_id, { id: ds.pbi_id, name: ds.name });
      ctx = { connection: connectionName(ds) };
    } else if (t.source?.raw_table) {
      if (!rawSheets.has(t.source.id)) {
        const names = sqlite.query(`SELECT * FROM ${t.source.raw_table} LIMIT 0`).columnNames;
        const raw = book.addWorksheet(sheetName(`Data ${t.source.name}`, used));
        raw.addRow(names).font = { bold: true };
        for (const values of sqlite.query(`SELECT * FROM ${t.source.raw_table}`).values() as unknown[][]) raw.addRow(values as ExcelJS.CellValue[]);
        rawSheets.set(t.source.id, { name: raw.name, columns: names });
      }
      ctx = { rawSheet: rawSheets.get(t.source.id)!.name, rawColumns: rawSheets.get(t.source.id)!.columns };
    }
    writeTable(book, ws, d, t, ctx);
  }
  if (!tables.length) book.addWorksheet("Analysis").getCell("A1").value = analysis.title;
  const data = new Uint8Array(await book.xlsx.writeBuffer());
  return withConnections(data, [...models.values()]);
}

export { valueDax };
