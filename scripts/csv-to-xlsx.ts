/** Usage: bun scripts/csv-to-xlsx.ts <file.csv> [out.xlsx] — converts a CSV into a formatted Excel table at A1 (output defaults to the CSV's folder). */
import ExcelJS from "exceljs";
import { readFileSync } from "node:fs";
import { basename, dirname, extname, join } from "node:path";

/**
 * Options (repeatable): --choice "Column=value:color,value:color"
 * Adds a dropdown list (data validation) to the column and fills each value's cell with its color (name or hex, optional).
 * Example: --choice "Status=Proposed:grey,In revision:orange,Validated:green"
 */
const COLORS: Record<string, string> = {
  red: "F8C9C4", orange: "FBD9A8", yellow: "FFF0A6", green: "C6E5B3", blue: "C5D9F1", purple: "DCC8EA", grey: "D9D9D9", gray: "D9D9D9", gold: "E7DDB9",
};
const choices: { column: string; values: { value: string; color?: string }[] }[] = [];
const positional: string[] = [];
const argv = process.argv.slice(2);
for (let i = 0; i < argv.length; i++) {
  if (argv[i] === "--choice") {
    const spec = argv[++i] ?? "";
    const eq = spec.indexOf("=");
    if (eq < 1) throw new Error(`Invalid --choice "${spec}" (expected Column=value:color,value:color)`);
    const values = spec.slice(eq + 1).split(",").map((p) => {
      const colon = p.lastIndexOf(":");
      const name = colon > -1 ? p.slice(colon + 1).trim().replace(/^#/, "") : "";
      const color = !name ? undefined : COLORS[name.toLowerCase()] ?? (/^[0-9a-f]{6}$/i.test(name) ? name.toUpperCase() : undefined);
      if (colon > -1 && !color) return { value: p.trim() }; // the colon belongs to the value
      return { value: (colon > -1 ? p.slice(0, colon) : p).trim(), color };
    }).filter((v) => v.value);
    choices.push({ column: spec.slice(0, eq).trim(), values });
  } else positional.push(argv[i]);
}
const input = positional[0];
if (!input) {
  console.error('Usage: bun scripts/csv-to-xlsx.ts <file.csv> [out.xlsx] [--choice "Column=value:color,value:color"]...');
  process.exit(1);
}
const output = positional[1] ?? join(dirname(input), basename(input, extname(input)) + ".xlsx");

const bytes = readFileSync(input);
let text: string;
try {
  text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
} catch {
  text = new TextDecoder("windows-1252").decode(bytes);
}
text = text.replace(/^\uFEFF/, "");

const firstLine = text.split(/\r?\n/, 1)[0];
const sep = [",", ";", "\t", "|"].map((s) => ({ s, n: firstLine.split(s).length - 1 })).sort((a, b) => b.n - a.n)[0].s;

function parse(src: string, sep: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [], cell = "", quoted = false;
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (quoted) {
      if (c === '"') {
        if (src[i + 1] === '"') { cell += '"'; i++; } else quoted = false;
      } else cell += c;
    } else if (c === '"') quoted = true;
    else if (c === sep) { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && src[i + 1] === "\n") i++;
      row.push(cell); cell = "";
      rows.push(row); row = [];
    } else cell += c;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((v) => v !== ""));
}

const data = parse(text, sep);
if (!data.length) throw new Error("Empty CSV");
const cols = Math.max(...data.map((r) => r.length));
const rows = data.map((r) => Array.from({ length: cols }, (_, i) => r[i] ?? ""));
const headers = rows[0].map((h, i) => (h.trim() || `Column${i + 1}`));
// Table column names must be unique
const seen = new Map<string, number>();
const names = headers.map((h) => {
  const n = (seen.get(h.toLowerCase()) ?? 0) + 1;
  seen.set(h.toLowerCase(), n);
  return n > 1 ? `${h}_${n}` : h;
});

const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("Data");
const body = rows.slice(1);
ws.addTable({
  name: "Data",
  ref: "A1",
  headerRow: true,
  style: { theme: undefined, showRowStripes: false },
  columns: names.map((name) => ({ name, filterButton: true })),
  rows: body.length ? body : [names.map(() => "")],
});

const side = { style: "thin" as const, color: { argb: "FF000000" } };
const border = { top: side, left: side, bottom: side, right: side };
const lastRow = body.length ? rows.length : 2;
for (let r = 1; r <= lastRow; r++) {
  const row = ws.getRow(r);
  row.height = 20;
  for (let c = 1; c <= cols; c++) {
    const cell = row.getCell(c);
    cell.border = border;
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: r === 1 ? "FFE7E6E6" : "FFFFFFFF" } };
    cell.alignment = { vertical: "middle" };
    if (r === 1) cell.font = { bold: true };
  }
}
for (let c = 0; c < cols; c++) {
  const longest = Math.max(names[c].length + 3, ...body.map((r) => Math.max(...r[c].split("\n").map((l) => l.length))));
  ws.getColumn(c + 1).width = Math.min(longest + 2, 100);
}

for (const { column, values } of choices) {
  const c = names.findIndex((n) => n.toLowerCase() === column.toLowerCase());
  if (c < 0) throw new Error(`--choice: column "${column}" not found (columns: ${names.join(", ")})`);
  const list = values.map((v) => v.value).join(",");
  if (list.length > 255) throw new Error(`--choice ${column}: list longer than 255 characters`);
  const col = ws.getColumn(c + 1).letter;
  const ref = `${col}2:${col}${lastRow}`;
  for (let r = 2; r <= lastRow; r++) {
    ws.getCell(r, c + 1).dataValidation = {
      type: "list", allowBlank: true, formulae: [`"${list.replaceAll('"', '""')}"`],
      showErrorMessage: true, errorTitle: "Invalid value", error: `Choose one of: ${list}`,
    };
  }
  const rules = values.filter((v) => v.color).map((v) => ({
    type: "cellIs" as const, operator: "equal" as const, priority: 1, formulae: [`"${v.value.replaceAll('"', '""')}"`],
    style: { fill: { type: "pattern" as const, pattern: "solid" as const, bgColor: { argb: "FF" + v.color }, fgColor: { argb: "FF" + v.color } } },
  }));
  if (rules.length) ws.addConditionalFormatting({ ref, rules });
}

await wb.xlsx.writeFile(output);
console.log(`${output} (${body.length} rows, ${cols} columns, separator ${JSON.stringify(sep)})`);
