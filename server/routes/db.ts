/**
 * The Library's grid: the tables as the user may see them, edited cell by cell. Everything goes through the same SQL
 * as the AI (server/db/sql.ts: their rows only, the elements' checks, undo kept), with the user's own elements
 * writable; library items are changed in name, description and who sees them only.
 */
import { columnsOf, resultText, runSql, TABLES } from "../db/sql";
import { currentUserId, row, rows } from "../db";

const lit = (v: unknown) => (v === null || v === undefined || v === "" ? "NULL" : typeof v === "number" ? String(v) : typeof v === "boolean" ? (v ? "1" : "0") : `'${String(v).replace(/'/g, "''")}'`);
const q = (n: string) => `"${n.replace(/"/g, '""')}"`;

function tableOf(name: string) {
  if (!TABLES[name]) throw Object.assign(new Error(`No table ${name}`), { status: 404 });
  const hidden = new Set(TABLES[name].hidden ?? []);
  return { name, columns: columnsOf(name).filter((c) => !hidden.has(c.name)) };
}
const columnOf = (t: ReturnType<typeof tableOf>, c: string) => {
  if (!t.columns.some((x) => x.name === c)) throw Object.assign(new Error(`No column ${c} in ${t.name}`), { status: 400 });
  return q(c);
};
const keyOf = (t: ReturnType<typeof tableOf>) => (t.columns.some((c) => c.name === "id") ? "id" : "rowid");

/** Rows of a table: `where` as column = value pairs (a parent's rows), sorted, a page at a time. */
export async function readTable(name: string, o: { where?: Record<string, string>; search?: string; limit?: number; offset?: number }) {
  const t = tableOf(name);
  const conds = Object.entries(o.where ?? {}).map(([c, v]) => `${columnOf(t, c)} = ${/^-?\d+$/.test(v) ? v : lit(v)}`);
  if (o.search) {
    const text = t.columns.filter((c) => /TEXT/i.test(c.type) && c.name !== "markdown").map((c) => q(c.name));
    if (text.length) conds.push(`(${text.map((c) => `${c} LIKE ${lit(`%${o.search}%`)}`).join(" OR ")})`);
  }
  const where = conds.length ? ` WHERE ${conds.join(" AND ")}` : "";
  const key = keyOf(t);
  const shown = t.columns.map((c) => (c.name === "markdown" ? `substr("markdown", 1, 300) AS "markdown"` : q(c.name)));
  const limit = Math.min(o.limit ?? 200, 1000);
  const r = await runSql([`SELECT ${key === "rowid" ? "rowid AS rowid, " : ""}${shown.join(", ")} FROM ${q(name)}${where} ORDER BY ${key} LIMIT ${limit} OFFSET ${o.offset ?? 0}`, `SELECT count(*) AS n FROM ${q(name)}${where}`], { userId: currentUserId(), writable: [], maxRows: limit });
  return { table: name, key, columns: t.columns.map((c) => ({ name: c.name, type: c.type, notnull: !!c.notnull, pk: !!c.pk, default: c.dflt_value })), readOnly: !!TABLES[name].readOnly, rows: r.results[0].rows ?? [], total: Number(r.results[1].rows?.[0]?.n ?? 0) };
}

const WRITABLE = [{ owned: true as const }];
/** A change refused (checks, rights, SQL) is the request's fault: 400 unless it says otherwise. */
const refused = (e: unknown): never => {
  throw Object.assign(e instanceof Error ? e : new Error(String(e)), { status: (e as { status?: number }).status ?? 400 });
};

/** Changes cells of a row (as the user, their own elements only). */
export async function updateRow(name: string, id: string, values: Record<string, unknown>) {
  const t = tableOf(name);
  const sets = Object.entries(values).map(([c, v]) => `${columnOf(t, c)} = ${lit(v)}`);
  if (!sets.length) return { ok: true };
  const r = await runSql([`UPDATE ${q(name)} SET ${sets.join(", ")} WHERE ${keyOf(t)} = ${Number(id)}`], { userId: currentUserId(), writable: WRITABLE }).catch(refused);
  return { ok: true, text: resultText(r) };
}

export async function insertRow(name: string, values: Record<string, unknown>) {
  const t = tableOf(name);
  const cols = Object.keys(values).map((c) => columnOf(t, c));
  const r = await runSql([cols.length ? `INSERT INTO ${q(name)} (${cols.join(", ")}) VALUES (${Object.values(values).map(lit).join(", ")})` : `INSERT INTO ${q(name)} DEFAULT VALUES`], { userId: currentUserId(), writable: [{ owned: true }, { created: true, kinds: ["presentation", "analysis", "layout", "messenger"] }] }).catch(refused);
  const id = r.changes.find((c) => c.table === name)?.after?.id;
  return { ok: true, id, text: resultText(r) };
}

export async function deleteRow(name: string, id: string) {
  const t = tableOf(name);
  const r = await runSql([`DELETE FROM ${q(name)} WHERE ${keyOf(t)} = ${Number(id)}`], { userId: currentUserId(), writable: WRITABLE }).catch(refused);
  return { ok: true, text: resultText(r) };
}

/**
 * The Presenter's Content tab: the slides' markdown as one text, a slide per block between `---` lines. Each block is
 * written to the slide at its place (its layout, fields and Power BI views kept); more blocks make slides (the layout of
 * the one before), fewer remove the last ones. One batch: undone whole.
 */
export async function writeSlidesText(presentationId: number, text: string) {
  if (row<{ owner_id: number }>("SELECT owner_id FROM presentation WHERE id = ?", presentationId)?.owner_id !== currentUserId()) throw Object.assign(new Error(`Presentation ${presentationId} is not yours.`), { status: 403 });
  const slides = rows<{ id: number; position: number; layout_id: number | null; markdown: string }>("SELECT id, position, layout_id, markdown FROM slide WHERE presentation_id = ? ORDER BY position, id", presentationId);
  const blocks = text.replace(/\r\n/g, "\n").split(/^---[ \t]*$/m).map((b) => b.trim());
  if (blocks.length > 1 && !blocks.at(-1)) blocks.pop();
  const str = (v: string) => `'${v.replace(/'/g, "''")}'`;
  const layoutOf = (i: number) => slides[Math.min(i, slides.length) - 1]?.layout_id ?? row<{ id: number }>("SELECT id FROM layout WHERE key = 'content' AND builtin = 1")?.id ?? null;
  const last = slides.at(-1)?.position ?? 0;
  const statements = [
    ...blocks.flatMap((b, i) => (i < slides.length ? (slides[i].markdown.trim() === b ? [] : [`UPDATE slide SET markdown = ${str(b)} WHERE id = ${slides[i].id}`]) : [`INSERT INTO slide (presentation_id, position, layout_id, markdown) VALUES (${presentationId}, ${last + i - slides.length + 1}, ${lit(layoutOf(i))}, ${str(b)})`])),
    ...slides.slice(blocks.length).map((x) => `DELETE FROM slide WHERE id = ${x.id}`),
  ];
  if (!statements.length) return { ok: true };
  const r = await runSql(statements, { userId: currentUserId(), writable: [{ kind: "presentation", id: presentationId }] }).catch(refused);
  return { ok: true, text: resultText(r) };
}

/** Everything the user may see, as JSON (the library and their work; documents' markdown included). */
/** Every row of a table the user may see, every column but the hidden ones (documents' markdown whole). */
function allRows(name: string, userId: number) {
  const a = TABLES[name];
  const hidden = new Set(a.hidden ?? []);
  const cols = columnsOf(name).filter((c) => !hidden.has(c.name)).map((c) => c.name);
  return { cols, rows: rows<Record<string, unknown>>(`SELECT ${cols.map(q).join(", ")} FROM ${q(name)} WHERE ${a.visible.replaceAll("main.", "").replaceAll("$u", String(userId))}`) };
}

/** A CSV cell: quoted when needed, objects as JSON. */
const csvCell = (v: unknown) => {
  if (v === null || v === undefined) return "";
  const s = typeof v === "object" ? JSON.stringify(v) : String(v);
  return /[",\r\n;]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
};

/** One table as a file (the Library's "Export" of a table): JSON (rows as objects) or CSV (";" and UTF-8 with BOM: Excel in French opens it in columns). */
export function exportTable(name: string, format: "json" | "csv") {
  if (!TABLES[name] || name === "user") throw Object.assign(new Error(`No table ${name}`), { status: 404 });
  const { cols, rows: list } = allRows(name, currentUserId());
  if (format === "json") return { type: "application/json", body: JSON.stringify(list, null, 2) };
  return { type: "text/csv; charset=utf-8", body: `\ufeff${[cols.join(";"), ...list.map((r) => cols.map((c) => csvCell(r[c])).join(";"))].join("\r\n")}` };
}

export function exportAll() {
  const userId = currentUserId();
  const out: Record<string, unknown[]> = {};
  for (const name of Object.keys(TABLES)) if (name !== "user") out[name] = allRows(name, userId).rows;
  return { exportedAt: new Date().toISOString(), user: row("SELECT account, name FROM user WHERE id = ?", userId), tables: out };
}
