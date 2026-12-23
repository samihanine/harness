/**
 * A query of an analysis page (shared/mdx.ts) computed: on a semantic model, one DAX query (SUMMARIZECOLUMNS of the
 * group columns, the filters and the values; a total row with the same filters) or the DAX written in the page; on
 * files of the project, a SELECT on a database in memory where each CSV or Excel sheet is a table (files.ts). Results
 * are kept a few minutes (the screen, the assistant and the Excel export share them).
 */
import type { Conditional, QueryColumn, QueryData, QueryFilter, QuerySpec } from "@shared/mdx";
import { dax } from "../pbi/dax";
import { currentUserId, row } from "../db";
import { allowedSql } from "../library/access";
import { datasetRef, type DatasetRow } from "../library/datasets";
import type { ModelInfo } from "../pbi/model";
import type { ProjectRow } from "../projects";
import { fileTables, selectOnly } from "./files";

export type { Conditional, QueryColumn, QueryData, QueryFilter, QuerySpec };

/** The semantic model a page names: dataset id, Power BI id or name, among those the user may see. */
export function modelNamed(name: string): DatasetRow {
  const visible = `(public = 1 OR owner_id = ?)${allowedSql("dataset")}`;
  const u = currentUserId();
  const d =
    (/^\d+$/.test(name) ? row<DatasetRow>(`SELECT * FROM dataset WHERE id = ? AND ${visible}`, Number(name), u) : undefined) ??
    row<DatasetRow>(`SELECT * FROM dataset WHERE lower(pbi_id) = lower(?) AND ${visible}`, name, u) ??
    row<DatasetRow>(`SELECT * FROM dataset WHERE lower(name) = lower(?) AND ${visible} ORDER BY id LIMIT 1`, name, u);
  if (!d) throw new Error(`No semantic model "${name}" in the library (dataset id, name or Power BI id).`);
  return d;
}

/* ----------------------------------------- DAX ----------------------------------------- */

const AGG: Record<string, string> = { sum: "SUM", avg: "AVERAGE", average: "AVERAGE", count: "COUNT", countnonnull: "COUNTA", countrows: "COUNTROWS", min: "MIN", max: "MAX", distinctcount: "DISTINCTCOUNT", median: "MEDIAN" };
const daxText = (v: unknown) => (typeof v === "number" || typeof v === "boolean" ? String(v).toUpperCase() : /^\d{4}-\d{2}-\d{2}/.test(String(v)) ? `DATEVALUE("${String(v).slice(0, 10)}")` : `"${String(v).replace(/"/g, '""')}"`);

/** A value column as DAX: [Measure], Sum('T'[C]) → SUM('T'[C]), or the expression as written. */
export const valueDax = (e: string) => {
  const m = e.trim().match(/^(\w+)\s*\(\s*('(?:[^']|'')+'|\w+)\s*\[([^\]]+)\]\s*\)$/);
  return m && AGG[m[1].toLowerCase()] ? `${AGG[m[1].toLowerCase()]}(${m[2].startsWith("'") ? m[2] : `'${m[2]}'`}[${m[3]}])` : e.trim();
};
/** A column reference as written ('T'[C] or T[C]) → 'T'[C]. */
const colDax = (e: string) => e.trim().replace(/^(\w+)\[/, "'$1'[");

function filterDax(f: QueryFilter) {
  const c = colDax(f.field);
  const v = f.values;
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
      throw new Error(`filter on ${f.field}: operator "${f.operator}" (in, not in, between, contains, =, <>, >, >=, <, <=, is blank, is not blank)`);
  }
}

export function daxQueries(t: QuerySpec) {
  if (t.body) return { main: t.body };
  const groups = t.columns.filter((c) => c.kind === "group");
  const vals = t.columns.filter((c) => c.kind === "value");
  if (!t.columns.length) throw new Error("The query has no column.");
  const filters = t.filters.map(filterDax).filter(Boolean) as string[];
  const named = vals.map((c, i) => `"v${i}", ${valueDax(c.expression)}`);
  const summarize = `SUMMARIZECOLUMNS(${[...groups.map((g) => colDax(g.expression)), ...filters, ...named].join(", ")})`;
  const select = `SELECTCOLUMNS(${summarize}, ${[...groups.map((g, i) => `"g${i}", ${colDax(g.expression)}`), ...vals.map((_, i) => `"v${i}", [v${i}]`)].join(", ")})`;
  const sortCol = sortOf(t);
  const body = t.top ? `TOPN(${t.top}, ${select}${sortCol ? `, [${sortCol.key}], ${sortCol.desc ? "DESC" : "ASC"}` : ""})` : select;
  const main = `EVALUATE ${body}${sortCol ? `\nORDER BY [${sortCol.key}] ${sortCol.desc ? "DESC" : "ASC"}` : groups.length ? `\nORDER BY ${groups.map((_, i) => `[g${i}]`).join(", ")}` : ""}`;
  const total = t.totals && vals.length && groups.length ? `EVALUATE CALCULATETABLE(ROW(${vals.map((c, i) => `"v${i}", ${valueDax(c.expression)}`).join(", ")})${filters.length ? `, ${filters.join(", ")}` : ""})` : undefined;
  return { main, total };
}

/** The sort column ("Revenue desc") as its key in the query (g0 / v1). */
function sortOf(t: QuerySpec) {
  if (!t.sort) return undefined;
  const m = t.sort.trim().match(/^(.*?)(?:\s+(asc|desc))?$/i)!;
  const name = m[1].replace(/^"|"$/g, "");
  const groups = t.columns.filter((c) => c.kind === "group");
  const vals = t.columns.filter((c) => c.kind === "value");
  const gi = groups.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  const vi = vals.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  if (gi < 0 && vi < 0) throw new Error(`sort "${t.sort}": no column named "${name}" (columns: ${t.columns.map((c) => c.name).join(", ")})`);
  return { key: gi >= 0 ? `g${gi}` : `v${vi}`, desc: /desc/i.test(m[2] ?? "") };
}

/* ----------------------------------------- SQL ----------------------------------------- */

const ident = (e: string) => (/^[A-Za-z_]\w*$/.test(e) || /^".*"$/.test(e) || /[()*]/.test(e) ? e : `"${e.replace(/"/g, '""')}"`);
const sqlText = (v: unknown) => (typeof v === "number" ? String(v) : `'${String(v).replace(/'/g, "''")}'`);

function filterSql(f: QueryFilter) {
  const c = ident(f.field.trim().replace(/^'[^']*'\[(.*)\]$/, "$1").replace(/^\[(.*)\]$/, "$1"));
  const v = f.values;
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
      throw new Error(`filter on ${f.field}: operator "${f.operator}"`);
  }
}

export function sqlQueries(t: QuerySpec, raw = "data"): { main: string; total?: string } {
  if (t.body) return { main: selectOnly(t.body) };
  const groups = t.columns.filter((c) => c.kind === "group");
  const vals = t.columns.filter((c) => c.kind === "value");
  const where = t.filters.map(filterSql).filter(Boolean);
  const cols = [...groups.map((g, i) => `${ident(g.expression)} AS g${i}`), ...vals.map((v, i) => `${v.expression} AS v${i}`)];
  const sort = sortOf(t);
  const main = `SELECT ${cols.join(", ")} FROM ${raw}${where.length ? ` WHERE ${where.join(" AND ")}` : ""}${groups.length && vals.length ? ` GROUP BY ${groups.map((_, i) => `g${i}`).join(", ")}` : ""}${sort ? ` ORDER BY ${sort.key} ${sort.desc ? "DESC" : "ASC"}` : groups.length ? ` ORDER BY ${groups.map((_, i) => `g${i}`).join(", ")}` : ""} LIMIT ${t.top ?? 5000}`;
  const total = t.totals && vals.length && groups.length ? `SELECT ${vals.map((v, i) => `${v.expression} AS v${i}`).join(", ")} FROM ${raw}${where.length ? ` WHERE ${where.join(" AND ")}` : ""}` : undefined;
  return { main, total };
}

/* --------------------------------------- Computing --------------------------------------- */

const results = new Map<string, { at: number; data: Promise<QueryData> }>();
const MAX_ROWS = 5000;
const KEEP = 300_000;

/** A query's rows (computed, or the same one's kept for a few minutes). */
export async function queryData(project: ProjectRow, q: QuerySpec, fresh = false): Promise<QueryData> {
  const files = q.files.length ? await fileTables(project, q.files) : undefined;
  const key = JSON.stringify([currentUserId(), project.id, files?.key, q]);
  const hit = results.get(key);
  if (!fresh && hit && hit.at > Date.now() - KEEP) return hit.data;
  const data = files ? computeFiles(q, files) : computeModel(q);
  results.set(key, { at: Date.now(), data });
  if (results.size > 200) for (const [k, r] of results) if (r.at < Date.now() - KEEP || results.size > 200) results.delete(k);
  data.catch(() => results.delete(key));
  return data;
}

/** Shown in the page's order: groups, then values, as the query gives them; the total's label under the first group. */
const totalRow = (q: QuerySpec, values: unknown[] | undefined) => (values ? [...q.columns.filter((c) => c.kind === "group").map((_, i) => (i ? null : "Total")), ...values] : undefined);
const shownColumns = (q: QuerySpec) => [...q.columns.filter((c) => c.kind === "group"), ...q.columns.filter((c) => c.kind === "value")].map((c) => ({ name: c.name, kind: c.kind }));

async function computeModel(q: QuerySpec): Promise<QueryData> {
  const started = Date.now();
  const d = modelNamed(q.model!);
  if (!q.body) {
    const { modelOfRows } = await import("../library/datasets");
    const errors = checkQuery(q, modelOfRows(d.id));
    if (errors.length) throw new Error(errors.join("; "));
  }
  const dq = daxQueries(q);
  const [main, total] = await Promise.all([dax(datasetRef(d), dq.main), dq.total ? dax(datasetRef(d), dq.total) : undefined]);
  const base = { name: q.name, source: d.name, query: dq.main, truncated: main.truncated };
  if (q.body) {
    const names = main.length ? Object.keys(main[0]) : [];
    return { ...base, columns: names.map((n) => ({ name: n.replace(/^.*\[(.*)\]$/, "$1"), kind: main.some((r) => typeof r[n] === "number") ? "value" : "group" })), rows: main.slice(0, MAX_ROWS).map((r) => names.map((n) => r[n])), ms: Date.now() - started };
  }
  const pick = (r: Record<string, unknown>, k: string) => r[Object.keys(r).find((x) => x === `[${k}]` || x === k || x.endsWith(`[${k}]`)) ?? k];
  const g = q.columns.filter((c) => c.kind === "group").length;
  const v = q.columns.length - g;
  const line = (r: Record<string, unknown>) => [...Array.from({ length: g }, (_, i) => pick(r, `g${i}`)), ...Array.from({ length: v }, (_, i) => pick(r, `v${i}`))];
  return { ...base, columns: shownColumns(q), rows: main.slice(0, MAX_ROWS).map(line), total: totalRow(q, total?.[0] ? line(total[0]).slice(g) : undefined), ms: Date.now() - started };
}

async function computeFiles(q: QuerySpec, files: Awaited<ReturnType<typeof fileTables>>): Promise<QueryData> {
  const started = Date.now();
  const s = sqlQueries(q);
  const stmt = files.db.query(s.main);
  const all = stmt.values() as unknown[][];
  const base = { name: q.name, source: q.files.join(", "), query: s.main, truncated: all.length > MAX_ROWS ? all.length : undefined, rows: all.slice(0, MAX_ROWS) };
  if (q.body) return { ...base, columns: stmt.columnNames.map((n, i) => ({ name: n, kind: all.some((r) => typeof r[i] === "number") ? "value" : "group" })), ms: Date.now() - started };
  return { ...base, columns: shownColumns(q), total: totalRow(q, s.total ? (files.db.query(s.total).values()[0] as unknown[]) : undefined), ms: Date.now() - started };
}

/* ---------------------------------------- Checks ---------------------------------------- */

/** Names of a query's columns and filters checked against its model. */
export function checkQuery(t: QuerySpec, info: ModelInfo | undefined): string[] {
  const errors: string[] = [];
  if (t.body || !info?.tables.length) return errors;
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
    if (e) errors.push(`filter on ${f.field}: ${e}`);
  }
  return errors;
}
