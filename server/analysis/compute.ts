/**
 * An analysis table computed from its rows: on a semantic model, one DAX query (SUMMARIZECOLUMNS of the group columns,
 * the filters and the values; a total row with the same filters); on uploaded data, one SELECT over its raw table
 * (GROUP BY the group columns). Results are kept a few minutes per table version (the screen and the AI share them).
 */
import { dax } from "../pbi/dax";
import { row, rows, sqlite } from "../db";
import { datasetRef, datasetRow, modelOfRows } from "../library/datasets";
import type { ModelInfo } from "../pbi/model";

export type TableRow = { id: number; analysis_id: number; source_id: number | null; name: string; position: number; description: string | null; sort: string | null; top: number | null; totals: number; query: string | null };
export type ColumnRow = { id: number; table_id: number; name: string; position: number; kind: "group" | "value"; expression: string; format: string | null; width: number | null };
export type FilterRow = { id: number; table_id: number; field: string; operator: string; values: string | null };
export type FormatRow = { id: number; table_id: number; column_name: string; rule: string; value1: string | null; value2: string | null; fill: string | null; font_color: string | null; bold: number | null };
export type SourceRow = { id: number; analysis_id: number; type: "semantic_model" | "raw_data"; name: string; dataset_id: number | null; file_id: string | null; sheet: string | null; raw_table: string | null; row_count: number | null; columns: string | null };
export type TableData = { table: TableRow; source?: SourceRow; columns: { name: string; kind: string; format: string | null; width: number | null }[]; rows: unknown[][]; total?: unknown[]; formats: FormatRow[]; query: string; truncated?: number; ms: number };

export const tableRows = (id: number) => {
  const table = row<TableRow>("SELECT * FROM analysis_table WHERE id = ?", id);
  if (!table) throw new Error(`No analysis table ${id}`);
  return {
    table,
    source: table.source_id ? row<SourceRow>("SELECT * FROM source WHERE id = ?", table.source_id) : undefined,
    columns: rows<ColumnRow>("SELECT * FROM analysis_column WHERE table_id = ? ORDER BY position, id", id),
    filters: rows<FilterRow>("SELECT * FROM analysis_filter WHERE table_id = ? ORDER BY id", id),
    formats: rows<FormatRow>("SELECT * FROM analysis_format WHERE table_id = ? ORDER BY id", id),
  };
};

/* ----------------------------------------- DAX ----------------------------------------- */

const AGG: Record<string, string> = { sum: "SUM", avg: "AVERAGE", average: "AVERAGE", count: "COUNT", countnonnull: "COUNTA", countrows: "COUNTROWS", min: "MIN", max: "MAX", distinctcount: "DISTINCTCOUNT", median: "MEDIAN" };
const daxText = (v: unknown) => (typeof v === "number" || typeof v === "boolean" ? String(v).toUpperCase() : /^\d{4}-\d{2}-\d{2}/.test(String(v)) ? `DATEVALUE("${String(v).slice(0, 10)}")` : `"${String(v).replace(/"/g, '""')}"`);
const values = (f: { values: string | null }) => {
  if (!f.values) return [];
  try {
    const v = JSON.parse(f.values);
    return Array.isArray(v) ? v : [v];
  } catch {
    throw new Error(`filter values must be a JSON list, got ${f.values}`);
  }
};

/** A value column as DAX: [Measure], Sum('T'[C]) → SUM('T'[C]), or the expression as written. */
export const valueDax = (e: string) => {
  const m = e.trim().match(/^(\w+)\s*\(\s*('(?:[^']|'')+'|\w+)\s*\[([^\]]+)\]\s*\)$/);
  return m && AGG[m[1].toLowerCase()] ? `${AGG[m[1].toLowerCase()]}(${m[2].startsWith("'") ? m[2] : `'${m[2]}'`}[${m[3]}])` : e.trim();
};
/** A column reference as written ('T'[C] or T[C]) → 'T'[C]. */
const colDax = (e: string) => e.trim().replace(/^(\w+)\[/, "'$1'[");

function filterDax(f: FilterRow) {
  const c = colDax(f.field);
  const v = values(f);
  switch (f.operator) {
    case "in":
      return v.length ? `TREATAS({${v.map(daxText).join(", ")}}, ${c})` : undefined;
    case "not in":
      return v.length ? `FILTER(ALL(${c}), NOT ${c} IN {${v.map(daxText).join(", ")}})` : undefined;
    case "between":
      return `FILTER(ALL(${c}), ${c} >= ${daxText(v[0])} && ${c} <= ${daxText(v[1])})`;
    case "contains":
      return `FILTER(ALL(${c}), CONTAINSSTRING(${c}, ${daxText(v[0])}))`;
    case "=":
    case "<>":
    case ">":
    case ">=":
    case "<":
    case "<=":
      return `FILTER(ALL(${c}), ${c} ${f.operator} ${daxText(v[0])})`;
    case "is blank":
      return `FILTER(ALL(${c}), ISBLANK(${c}))`;
    case "is not blank":
      return `FILTER(ALL(${c}), NOT ISBLANK(${c}))`;
    default:
      throw new Error(`filter ${f.id}: operator "${f.operator}" (in, not in, between, contains, =, <>, >, >=, <, <=, is blank, is not blank)`);
  }
}

export function daxQueries(t: ReturnType<typeof tableRows>) {
  if (t.table.query) return { main: t.table.query };
  const groups = t.columns.filter((c) => c.kind === "group");
  const vals = t.columns.filter((c) => c.kind === "value");
  if (!t.columns.length) throw new Error("The table has no column yet.");
  const filters = t.filters.map(filterDax).filter(Boolean) as string[];
  const named = vals.map((c, i) => `"v${i}", ${valueDax(c.expression)}`);
  const summarize = `SUMMARIZECOLUMNS(${[...groups.map((g) => colDax(g.expression)), ...filters, ...named].join(", ")})`;
  const select = `SELECTCOLUMNS(${summarize}, ${[...groups.map((g, i) => `"g${i}", ${colDax(g.expression)}`), ...vals.map((_, i) => `"v${i}", [v${i}]`)].join(", ")})`;
  const sortCol = sortOf(t);
  const body = t.table.top ? `TOPN(${t.table.top}, ${select}${sortCol ? `, [${sortCol.key}], ${sortCol.desc ? "DESC" : "ASC"}` : ""})` : select;
  const main = `EVALUATE ${body}${sortCol ? `\nORDER BY [${sortCol.key}] ${sortCol.desc ? "DESC" : "ASC"}` : groups.length ? `\nORDER BY ${groups.map((_, i) => `[g${i}]`).join(", ")}` : ""}`;
  const total = t.table.totals && vals.length && groups.length ? `EVALUATE CALCULATETABLE(ROW(${vals.map((c, i) => `"v${i}", ${valueDax(c.expression)}`).join(", ")})${filters.length ? `, ${filters.join(", ")}` : ""})` : undefined;
  return { main, total };
}

/** The sort column ("Revenue desc") as its key in the query (g0 / v1). */
function sortOf(t: ReturnType<typeof tableRows>) {
  if (!t.table.sort) return undefined;
  const m = t.table.sort.trim().match(/^(.*?)(?:\s+(asc|desc))?$/i)!;
  const name = m[1].replace(/^"|"$/g, "");
  const groups = t.columns.filter((c) => c.kind === "group");
  const vals = t.columns.filter((c) => c.kind === "value");
  const gi = groups.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  const vi = vals.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  if (gi < 0 && vi < 0) throw new Error(`sort "${t.table.sort}": no column named "${name}" (columns: ${t.columns.map((c) => c.name).join(", ")})`);
  return { key: gi >= 0 ? `g${gi}` : `v${vi}`, desc: /desc/i.test(m[2] ?? "") };
}

/* ----------------------------------------- SQL ----------------------------------------- */

const ident = (e: string) => (/^[A-Za-z_]\w*$/.test(e) || /^".*"$/.test(e) || /[()*]/.test(e) ? e : `"${e.replace(/"/g, '""')}"`);
const sqlText = (v: unknown) => (typeof v === "number" ? String(v) : `'${String(v).replace(/'/g, "''")}'`);

function filterSql(f: FilterRow) {
  const c = ident(f.field.trim().replace(/^'[^']*'\[(.*)\]$/, "$1").replace(/^\[(.*)\]$/, "$1"));
  const v = values(f);
  switch (f.operator) {
    case "in":
      return v.length ? `${c} IN (${v.map(sqlText).join(", ")})` : undefined;
    case "not in":
      return v.length ? `${c} NOT IN (${v.map(sqlText).join(", ")})` : undefined;
    case "between":
      return `${c} BETWEEN ${sqlText(v[0])} AND ${sqlText(v[1])}`;
    case "contains":
      return `instr(${c}, ${sqlText(v[0])}) > 0`;
    case "is blank":
      return `(${c} IS NULL OR ${c} = '')`;
    case "is not blank":
      return `(${c} IS NOT NULL AND ${c} <> '')`;
    default:
      if (["=", "<>", ">", ">=", "<", "<="].includes(f.operator)) return `${c} ${f.operator} ${sqlText(v[0])}`;
      throw new Error(`filter ${f.id}: operator "${f.operator}"`);
  }
}

export function sqlQueries(t: ReturnType<typeof tableRows>) {
  const raw = t.source?.raw_table;
  if (!raw || !/^raw_\d+$/.test(raw)) throw new Error("The source has no raw table.");
  if (t.table.query) return { main: t.table.query };
  const groups = t.columns.filter((c) => c.kind === "group");
  const vals = t.columns.filter((c) => c.kind === "value");
  const where = t.filters.map(filterSql).filter(Boolean);
  const cols = [...groups.map((g, i) => `${ident(g.expression)} AS g${i}`), ...vals.map((v, i) => `${v.expression} AS v${i}`)];
  const sort = sortOf(t);
  const main = `SELECT ${cols.join(", ")} FROM ${raw}${where.length ? ` WHERE ${where.join(" AND ")}` : ""}${groups.length && vals.length ? ` GROUP BY ${groups.map((_, i) => `g${i}`).join(", ")}` : ""}${sort ? ` ORDER BY ${sort.key} ${sort.desc ? "DESC" : "ASC"}` : groups.length ? ` ORDER BY ${groups.map((_, i) => `g${i}`).join(", ")}` : ""} LIMIT ${t.table.top ?? 5000}`;
  const total = t.table.totals && vals.length && groups.length ? `SELECT ${vals.map((v, i) => `${v.expression} AS v${i}`).join(", ")} FROM ${raw}${where.length ? ` WHERE ${where.join(" AND ")}` : ""}` : undefined;
  return { main, total };
}

/* --------------------------------------- Computing --------------------------------------- */

const results = new Map<string, { at: number; data: Promise<TableData> }>();
const MAX_ROWS = 5000;

/** A table's rows (computed, or the same version's kept for a few minutes). */
export function tableData(id: number, fresh = false): Promise<TableData> {
  const t = tableRows(id);
  const key = JSON.stringify(t);
  const hit = results.get(`${id}`);
  if (!fresh && hit && hit.at > Date.now() - 300_000 && (hit as any).key === key) return hit.data;
  const data = compute(t);
  results.set(`${id}`, Object.assign({ at: Date.now(), data }, { key }));
  data.catch(() => results.delete(`${id}`));
  return data;
}

async function compute(t: ReturnType<typeof tableRows>): Promise<TableData> {
  const started = Date.now();
  if (!t.source) throw new Error(`Table "${t.table.name}" has no source: set analysis_table.source_id (a source of the analysis).`);
  const columns = t.table.query ? [] : t.columns.map((c) => ({ name: c.name, kind: c.kind, format: c.format, width: c.width }));
  const order = [...t.columns.filter((c) => c.kind === "group"), ...t.columns.filter((c) => c.kind === "value")];
  // Shown in the columns' order (groups and values may be mixed).
  const reorder = (r: unknown[]) => t.columns.map((c) => r[order.indexOf(c)]);
  if (t.source.type === "semantic_model") {
    const d = t.source.dataset_id ? datasetRow(t.source.dataset_id) : undefined;
    if (!d) throw new Error(`Source "${t.source.name}" has no semantic model.`);
    const q = daxQueries(t);
    const [main, total] = await Promise.all([dax(datasetRef(d), q.main), q.total ? dax(datasetRef(d), q.total) : undefined]);
    if (t.table.query) {
      const names = main.length ? Object.keys(main[0]) : [];
      return { table: t.table, source: t.source, columns: names.map((n) => ({ name: n.replace(/^.*\[(.*)\]$/, "$1"), kind: "value", format: null, width: null })), rows: main.slice(0, MAX_ROWS).map((r) => names.map((n) => r[n])), formats: t.formats, query: q.main, truncated: main.truncated, ms: Date.now() - started };
    }
    const keys = (r: Record<string, unknown>) => Object.keys(r);
    const pick = (r: Record<string, unknown>, k: string) => r[keys(r).find((x) => x === `[${k}]` || x === k || x.endsWith(`[${k}]`)) ?? k];
    const g = t.columns.filter((c) => c.kind === "group").length;
    const v = t.columns.filter((c) => c.kind === "value").length;
    const rowsOut = main.slice(0, MAX_ROWS).map((r) => reorder([...Array.from({ length: g }, (_, i) => pick(r, `g${i}`)), ...Array.from({ length: v }, (_, i) => pick(r, `v${i}`))]));
    const totalRow = total?.[0] ? reorder([...Array(g).fill(null), ...Array.from({ length: v }, (_, i) => pick(total[0], `v${i}`))]) : undefined;
    if (totalRow) totalRow[t.columns.findIndex((c) => c.kind === "group")] = "Total";
    return { table: t.table, source: t.source, columns, rows: rowsOut, total: totalRow, formats: t.formats, query: q.main, truncated: main.truncated, ms: Date.now() - started };
  }
  const q = sqlQueries(t);
  const main = sqlite.query(q.main).values() as unknown[][];
  if (t.table.query) {
    const names = sqlite.query(q.main).columnNames;
    return { table: t.table, source: t.source, columns: names.map((n) => ({ name: n, kind: "value", format: null, width: null })), rows: main, formats: t.formats, query: q.main, ms: Date.now() - started };
  }
  const total = q.total ? (sqlite.query(q.total).values()[0] as unknown[]) : undefined;
  const g = t.columns.filter((c) => c.kind === "group").length;
  const totalRow = total ? reorder([...Array(g).fill(null), ...total]) : undefined;
  if (totalRow) totalRow[t.columns.findIndex((c) => c.kind === "group")] = "Total";
  return { table: t.table, source: t.source, columns, rows: main.map(reorder), total: totalRow, formats: t.formats, query: q.main, ms: Date.now() - started };
}

/* ---------------------------------------- Checks ---------------------------------------- */

/** Names of a table's columns and filters checked against its source (model rows, or the raw table's columns). */
export function checkTable(t: ReturnType<typeof tableRows>, model: (datasetId: number) => ModelInfo | undefined): string[] {
  const errors: string[] = [];
  if (t.table.query || !t.source) return errors;
  if (t.source.type === "raw_data") {
    const cols = (t.source.columns ?? "").split(",").map((c) => c.trim().replace(/\s+\w+$/, "")).filter(Boolean);
    for (const c of t.columns.filter((x) => x.kind === "group")) if (!cols.includes(c.expression.replace(/^"|"$/g, ""))) errors.push(`column "${c.name}": no column "${c.expression}" in ${t.source.raw_table} (its columns: ${cols.slice(0, 40).join(", ")})`);
    return errors;
  }
  const info = t.source.dataset_id ? model(t.source.dataset_id) : undefined;
  if (!info) return errors;
  const columnOk = (ref: string) => {
    const m = colDax(ref).match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
    if (!m) return `"${ref}" is not a column reference ('Table'[Column])`;
    const table = info.tables.find((x) => x.name === m[1].replace(/''/g, "'"));
    if (!table) return `no table '${m[1]}' (tables: ${info.tables.filter((x) => !x.hidden).map((x) => x.name).slice(0, 30).join(", ")})`;
    if (!table.columns.some((c) => c.name === m[2])) return `no column [${m[2]}] in '${table.name}' (columns: ${table.columns.map((c) => c.name).slice(0, 40).join(", ")})`;
  };
  const measures = new Set(info.tables.flatMap((x) => x.measures.map((m) => m.name)));
  for (const c of t.columns) {
    if (c.kind === "group") {
      const e = columnOk(c.expression);
      if (e) errors.push(`column "${c.name}": ${e}`);
    } else {
      const m = c.expression.trim().match(/^\[([^\]]+)\]$/);
      if (m && !measures.has(m[1])) errors.push(`column "${c.name}": no measure [${m[1]}]${[...measures].filter((x) => x.toLowerCase().includes(m[1].toLowerCase().slice(0, 4))).slice(0, 5).map((x) => ` ([${x}]?)`).join("")}`);
      const agg = c.expression.trim().match(/^\w+\s*\((.*)\)$/);
      if (agg && /^'.*'\[.*\]$|^\w+\[.*\]$/.test(agg[1].trim())) {
        const e = columnOk(agg[1]);
        if (e) errors.push(`column "${c.name}": ${e}`);
      }
    }
  }
  for (const f of t.filters) {
    const e = /^\[/.test(f.field.trim()) ? undefined : columnOk(f.field);
    if (e) errors.push(`filter ${f.id}: ${e}`);
  }
  return errors;
}

export const modelOf = (datasetId: number) => modelOfRows(datasetId);
