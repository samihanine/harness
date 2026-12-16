/**
 * SQL for the AI (and the Library's grid): statements run on the database as one user, on a connection of their own
 * where every table is a TEMP VIEW of the real one (SQLite looks in the temp schema first) showing only the rows they
 * may see, without the columns kept for the files only (`raw`). Writes go through the views (INSTEAD OF triggers) and
 * every changed row is noted (temp triggers on the real tables, before and after), so a batch of statements is one
 * transaction that is checked before it is kept:
 * - each changed row must belong to an element the caller may change (the report, presentation or analysis of the
 *   conversation, its own state rows, the user's layouts…) — else nothing is kept;
 * - the element's checks run in the transaction (names, fields against the model, format names, types…), then its
 *   effects after (the report written to Power BI, the slides drawn, the view applied on screen); a failing effect
 *   undoes the batch.
 * Every batch is kept in `change`: undo puts it back.
 */
import { Database } from "bun:sqlite";
import { DB_FILE, rows as mainRows, run as mainRun, sqlite } from "./index";

export type ElementKind = "report" | "dataset" | "presentation" | "analysis" | "layout" | "resource" | "conversation" | "messenger" | "workbook";
export type Row = Record<string, any>;
export type Change = { table: string; rowid: number; op: "insert" | "update" | "delete"; before?: Row; after?: Row; element?: { kind: ElementKind; id: number | string } };
/**
 * What a caller may change: one element; the elements the user owns (all, or of some kinds: the Library's grid); or
 * only elements created in the same batch (a screen with nothing chosen yet creates its presentation, analysis…).
 */
export type Writable = { kind: ElementKind; id: number | string } | { owned: true; kinds?: ElementKind[] } | { created: true; kinds: ElementKind[] };
export type HookContext = { userId: number; conversationId?: string; batch: string; status?: (label: string) => void; effect?: (name: string, data?: unknown) => void; browser?: (action: string, args?: Record<string, unknown>) => Promise<unknown> };
export type Hook = {
  /** In the transaction, on the caller's connection: rows completed and checked; returns warnings, throws to refuse. */
  check?: (conn: Database, changes: Change[], ctx: HookContext) => string[] | void;
  /** After the batch is kept: files written, screens told. Throws to undo the batch. Returns a note for the result. */
  apply?: (changes: Change[], ctx: HookContext) => Promise<string | void>;
};

/* --------------------------------- What each table is --------------------------------- */

type TableAccess = {
  /** Rows the user sees (SQL on the real tables; `$u` = the user's id). */
  visible: string;
  /** The element a row belongs to: its kind and the column holding its id. */
  element?: { kind: ElementKind; column: string };
  /** Never written (read from Power BI, references, other users' work). */
  readOnly?: boolean;
  /** Columns the AI does not see (kept for the files). */
  hidden?: string[];
};

const ownDataset = "dataset_id IN (SELECT id FROM main.dataset WHERE public = 1 OR owner_id = $u)";
const ownReport = "report_id IN (SELECT id FROM main.report WHERE public = 1 OR owner_id = $u)";
const ownConversation = "conversation_id IN (SELECT id FROM main.conversation WHERE owner_id = $u)";
const ownPresentation = "presentation_id IN (SELECT id FROM main.presentation WHERE owner_id = $u)";
const ownAnalysis = "analysis_id IN (SELECT id FROM main.analysis WHERE owner_id = $u)";
const ownMessenger = "messenger_id IN (SELECT id FROM main.messenger WHERE owner_id = $u)";
const reportPart = (column = "report_id") => ({ kind: "report" as const, column });

export const TABLES: Record<string, TableAccess> = {
  user: { visible: "1", readOnly: true },
  dataset: { visible: "public = 1 OR owner_id = $u", element: { kind: "dataset", column: "id" } },
  model_table: { visible: ownDataset, readOnly: true },
  model_column: { visible: ownDataset, readOnly: true },
  measure: { visible: ownDataset, readOnly: true },
  relationship: { visible: ownDataset, readOnly: true },
  hierarchy: { visible: ownDataset, readOnly: true },
  report: { visible: "public = 1 OR owner_id = $u", element: reportPart("id"), hidden: [] },
  page: { visible: ownReport, element: reportPart(), hidden: ["raw"] },
  visual: { visible: ownReport, element: reportPart(), hidden: ["raw"] },
  visual_field: { visible: ownReport, element: reportPart(), hidden: ["raw"] },
  visual_property: { visible: ownReport, element: reportPart() },
  page_property: { visible: ownReport, element: reportPart() },
  filter: { visible: ownReport, element: reportPart(), hidden: ["raw"] },
  bookmark: { visible: ownReport, element: reportPart(), hidden: ["raw"] },
  report_measure: { visible: ownReport, element: reportPart() },
  report_state: { visible: ownConversation, element: { kind: "conversation", column: "conversation_id" }, hidden: ["bookmark"] },
  report_state_filter: { visible: ownConversation, element: { kind: "conversation", column: "conversation_id" } },
  presentation_state: { visible: ownConversation, element: { kind: "conversation", column: "conversation_id" } },
  analysis_state: { visible: ownConversation, element: { kind: "conversation", column: "conversation_id" } },
  presentation: { visible: "owner_id = $u", element: { kind: "presentation", column: "id" } },
  slide: { visible: ownPresentation, element: { kind: "presentation", column: "presentation_id" } },
  slide_visual: { visible: ownPresentation, element: { kind: "presentation", column: "presentation_id" } },
  slide_visual_filter: { visible: ownPresentation, element: { kind: "presentation", column: "presentation_id" } },
  layout: { visible: "public = 1 OR owner_id = $u", element: { kind: "layout", column: "id" } },
  layout_element: { visible: "layout_id IN (SELECT id FROM main.layout WHERE public = 1 OR owner_id = $u)", element: { kind: "layout", column: "layout_id" } },
  analysis: { visible: "owner_id = $u", element: { kind: "analysis", column: "id" } },
  source: { visible: ownAnalysis, element: { kind: "analysis", column: "analysis_id" } },
  analysis_table: { visible: ownAnalysis, element: { kind: "analysis", column: "analysis_id" } },
  analysis_column: { visible: ownAnalysis, element: { kind: "analysis", column: "analysis_id" } },
  analysis_filter: { visible: ownAnalysis, element: { kind: "analysis", column: "analysis_id" } },
  analysis_format: { visible: ownAnalysis, element: { kind: "analysis", column: "analysis_id" } },
  workbook: { visible: "owner_id = $u", element: { kind: "workbook", column: "id" } },
  conversation: { visible: "owner_id = $u", element: { kind: "conversation", column: "id" }, hidden: ["view"] },
  message: { visible: ownConversation, readOnly: true },
  document: { visible: "owner_id = $u", readOnly: true },
  resource: { visible: "public = 1 OR owner_id = $u", element: { kind: "resource", column: "id" } },
  messenger: { visible: "owner_id = $u", element: { kind: "messenger", column: "id" } },
  messenger_chat: { visible: ownMessenger, element: { kind: "messenger", column: "messenger_id" } },
  messenger_item: { visible: ownMessenger, element: { kind: "messenger", column: "messenger_id" } },
  visual_role: { visible: "1", readOnly: true },
  format_catalog: { visible: "1", readOnly: true },
};
/** Tables that exist but are nobody's business in SQL (tokens, sessions, files' leftovers, undo, migrations). */
const SEALED = ["session", "ms_token", "report_part", "change", "_migration"];

type ColumnInfo = { name: string; type: string; notnull: number; dflt_value: string | null; pk: number };
const columnsCache = new Map<string, ColumnInfo[]>();
export const columnsOf = (table: string) => {
  if (!columnsCache.has(table)) columnsCache.set(table, sqlite.query<ColumnInfo, []>(`PRAGMA table_info("${table}")`).all());
  return columnsCache.get(table)!;
};

/* --------------------------------- Each user's connection --------------------------------- */

const connections = new Map<number, { conn: Database; at: number; raw: Set<string> }>();
setInterval(() => {
  for (const [u, c] of connections) if (Date.now() - c.at > 20 * 60_000) (c.conn.close(), connections.delete(u));
}, 60_000).unref?.();

const q = (name: string) => `"${name}"`;

/** The temp schema of a user: views, their write triggers, the change log. */
function prepare(conn: Database, userId: number) {
  const ddl: string[] = ["CREATE TEMP TABLE _change (seq INTEGER PRIMARY KEY, tbl TEXT, rid INTEGER, op TEXT, before TEXT)"];
  for (const name of SEALED) ddl.push(`CREATE TEMP VIEW ${q(name)} AS SELECT NULL AS sealed WHERE 0`);
  for (const [name, a] of Object.entries(TABLES)) {
    const cols = columnsOf(name);
    const shown = cols.filter((c) => !a.hidden?.includes(c.name));
    const where = a.visible.replaceAll("$u", String(userId));
    ddl.push(`CREATE TEMP VIEW ${q(name)} AS SELECT ${shown.map((c) => q(c.name)).join(", ")} FROM main.${q(name)} WHERE ${where}`);
    if (a.readOnly) continue;
    const pk = cols.filter((c) => c.pk).map((c) => c.name);
    const key = pk.map((k) => `${q(k)} = OLD.${q(k)}`).join(" AND ");
    // New rows take the table's defaults for the columns the statement leaves out.
    // New rows belong to the user unless said.
    const value = (c: ColumnInfo) => (c.name === "owner_id" ? `COALESCE(NEW.owner_id, ${userId})` : c.dflt_value !== null ? `COALESCE(NEW.${q(c.name)}, ${c.dflt_value})` : `NEW.${q(c.name)}`);
    ddl.push(`CREATE TEMP TRIGGER ${q(`${name}_insert`)} INSTEAD OF INSERT ON ${q(name)} BEGIN INSERT INTO main.${q(name)} (${shown.map((c) => q(c.name)).join(", ")}) VALUES (${shown.map(value).join(", ")}); END`);
    ddl.push(`CREATE TEMP TRIGGER ${q(`${name}_update`)} INSTEAD OF UPDATE ON ${q(name)} BEGIN UPDATE main.${q(name)} SET ${shown.map((c) => `${q(c.name)} = NEW.${q(c.name)}`).join(", ")} WHERE ${key}; END`);
    ddl.push(`CREATE TEMP TRIGGER ${q(`${name}_delete`)} INSTEAD OF DELETE ON ${q(name)} BEGIN DELETE FROM main.${q(name)} WHERE ${key}; END`);
    const image = (who: "OLD" | "NEW") => `json_object(${cols.map((c) => `'${c.name}', ${who}.${q(c.name)}`).join(", ")})`;
    ddl.push(`CREATE TEMP TRIGGER ${q(`${name}_noted_insert`)} AFTER INSERT ON main.${q(name)} BEGIN INSERT INTO _change (tbl, rid, op) VALUES ('${name}', NEW.rowid, 'insert'); END`);
    ddl.push(`CREATE TEMP TRIGGER ${q(`${name}_noted_update`)} AFTER UPDATE ON main.${q(name)} BEGIN INSERT INTO _change (tbl, rid, op, before) VALUES ('${name}', OLD.rowid, 'update', ${image("OLD")}); END`);
    ddl.push(`CREATE TEMP TRIGGER ${q(`${name}_noted_delete`)} AFTER DELETE ON main.${q(name)} BEGIN INSERT INTO _change (tbl, rid, op, before) VALUES ('${name}', OLD.rowid, 'delete', ${image("OLD")}); END`);
  }
  conn.transaction(() => ddl.forEach((s) => conn.exec(s)))();
}

function connectionOf(userId: number) {
  let c = connections.get(userId);
  if (!c) {
    const conn = new Database(DB_FILE);
    conn.exec("PRAGMA foreign_keys = ON; PRAGMA busy_timeout = 8000;");
    prepare(conn, userId);
    c = { conn, at: 0, raw: new Set() };
    connections.set(userId, c);
  }
  c.at = Date.now();
  // The raw data tables of the user's analyses (uploaded sheets), as views too.
  const raw = mainRows<{ raw_table: string }>("SELECT raw_table FROM source WHERE raw_table IS NOT NULL AND analysis_id IN (SELECT id FROM analysis WHERE owner_id = ?)", userId).map((r) => r.raw_table);
  for (const t of raw) if (!c.raw.has(t) && /^raw_\d+$/.test(t)) (c.conn.exec(`CREATE TEMP VIEW IF NOT EXISTS ${t} AS SELECT * FROM main.${t}`), c.raw.add(t));
  return c;
}

/** Forgets a user's connection (after the schema of raw tables changed under it). */
export const resetConnection = (userId: number) => {
  connections.get(userId)?.conn.close();
  connections.delete(userId);
};

/* ------------------------------------- Checks ------------------------------------- */

const FORBIDDEN = /\b(attach|detach|pragma|vacuum|reindex|analyze|load_extension|savepoint|release|begin|commit|rollback|create|drop|alter)\b|\b(main|temp)\s*\.|\bsqlite_\w+/i;

/** The statement without comments and string literals (for the checks). */
const bare = (s: string) => s.replace(/--[^\n]*|\/\*[\s\S]*?\*\//g, " ").replace(/'(?:[^']|'')*'/g, "''");

function checkStatement(s: string, rawAllowed: Set<string>) {
  const b = bare(s);
  const bad = b.match(FORBIDDEN);
  if (bad) throw new Error(`"${bad[0]}" is not allowed: only SELECT, INSERT, UPDATE and DELETE on the tables (describe_tables lists them).`);
  for (const m of b.matchAll(/\braw_\d+\b/gi)) if (!rawAllowed.has(m[0].toLowerCase())) throw new Error(`No table ${m[0]}: the raw tables are the analyses' sources (source.raw_table).`);
  for (const t of SEALED) if (new RegExp(`\\b${t}\\b`, "i").test(b) && !TABLES[t]) throw new Error(`No table ${t}.`);
}

/* ----------------------------------- Hooks by element ----------------------------------- */

const hooks = new Map<ElementKind, Hook[]>();
/** An element's checks and effects (server/builder, server/presenter…): registered once at start. */
export function onChange(kind: ElementKind, hook: Hook) {
  hooks.set(kind, [...(hooks.get(kind) ?? []), hook]);
}

function owns(conn: Database, kind: ElementKind, id: number | string, userId: number, gone?: Map<string, Row>) {
  const table = kind === "conversation" ? "conversation" : kind;
  // An element removed by this batch: its owner as it was.
  const r = conn.query<{ owner_id: number | null }, [number | string]>(`SELECT owner_id FROM main.${q(table)} WHERE id = ?`).get(id) ?? (gone?.get(`${table}:${id}`) as { owner_id: number | null } | undefined);
  return !!r && r.owner_id === userId;
}

/** The rows removed by the batch, by table and id: their children removed with them are part of that removal. */
const removedRows = (changes: Change[]) => new Map(changes.filter((c) => c.op === "delete" && c.before?.id !== undefined).map((c) => [`${c.table}:${c.before!.id}`, c.before!]));
const PARENTS: [string, string][] = [["report_id", "report"], ["dataset_id", "dataset"], ["presentation_id", "presentation"], ["slide_id", "slide"], ["analysis_id", "analysis"], ["page_id", "page"], ["visual_id", "visual"], ["layout_id", "layout"], ["table_id", "model_table"], ["source_id", "source"], ["slide_visual_id", "slide_visual"]];
/** A row removed, or unlinked (set null), because its parent is removed in the same batch (the database's cascade). */
const cascaded = (c: Change, gone: Map<string, Row>) =>
  (c.op === "delete" && PARENTS.some(([col, table]) => c.before?.[col] != null && gone.has(`${table}:${c.before[col]}`) && !(c.table === table))) ||
  (c.op === "update" && Object.keys(c.after ?? {}).every((k) => c.after![k] === c.before?.[k] || (c.after![k] == null && PARENTS.some(([col, table]) => col === k && gone.has(`${table}:${c.before?.[k]}`)))));

const elementOf = (table: string, r: Row | undefined) => {
  const e = TABLES[table]?.element;
  return e && r && r[e.column] !== null && r[e.column] !== undefined ? { kind: e.kind, id: r[e.column] } : undefined;
};

/** The elements whose own row is inserted by the batch. */
const createdBy = (changes: Change[]) => new Set(changes.filter((c) => c.op === "insert" && TABLES[c.table]?.element?.column === "id").map((c) => `${c.element?.kind}:${c.after?.id}`));

function allowed(conn: Database, c: Change, writable: Writable[], userId: number, created: Set<string>, gone: Map<string, Row>) {
  const a = TABLES[c.table];
  if (cascaded(c, gone)) return undefined;
  if (!a || a.readOnly) return `${c.table} is read only`;
  for (const r of [c.before, c.after]) {
    if (!r) continue;
    const e = elementOf(c.table, r);
    if (!e) return `${c.table} row ${c.rowid} belongs to nothing you can change`;
    const ok = writable.some((w) =>
      "owned" in w ? (!w.kinds || w.kinds.includes(e.kind)) && owns(conn, e.kind, e.id, userId, gone)
      : "created" in w ? w.kinds.includes(e.kind) && created.has(`${e.kind}:${e.id}`) && owns(conn, e.kind, e.id, userId)
      : w.kind === e.kind && String(w.id) === String(e.id));
    if (!ok) return `${c.table} row ${r.id ?? c.rowid} belongs to ${e.kind} ${e.id}, which you cannot change here`;
  }
  return undefined;
}

/** A semantic model a report still uses is not removed (remove the reports first); anything else goes with its children. */
function inUse(changes: Change[]) {
  for (const gone of changes.filter((c) => c.op === "delete" && c.table === "dataset")) {
    const id = gone.before!.id;
    const users = changes.filter((c) => c.table === "report" && c.op === "update" && c.before?.dataset_id === id);
    if (users.length) throw new Error(`Semantic model ${id} "${gone.before!.name}" is used by report ${users.map((u) => `${u.before!.id} "${u.before!.name}"`).slice(0, 8).join(", ")}: remove those reports first. Nothing was changed.`);
  }
}

/* --------------------------------------- Running --------------------------------------- */

export type StatementResult = { sql: string; columns?: string[]; rows?: Row[]; truncated?: number; changes?: number; error?: string };
export type SqlResult = { results: StatementResult[]; changes: Change[]; batch?: string; warnings: string[]; notes: string[] };
export type SqlOptions = { userId: number; conversationId?: string; writable: Writable[]; maxRows?: number; status?: HookContext["status"]; effect?: HookContext["effect"]; browser?: HookContext["browser"] };

/** The changes of the transaction so far, one per row (first image before, the row now after). */
function collect(conn: Database): Change[] {
  const noted = conn.query<{ tbl: string; rid: number; op: Change["op"]; before: string | null }, []>("SELECT tbl, rid, op, before FROM _change ORDER BY seq").all();
  const byRow = new Map<string, Change>();
  for (const n of noted) {
    const key = `${n.tbl}:${n.rid}`;
    const was = byRow.get(key);
    const before = n.before ? (JSON.parse(n.before) as Row) : undefined;
    if (!was) byRow.set(key, { table: n.tbl, rowid: n.rid, op: n.op, before });
    else if (n.op === "delete") was.op = was.op === "insert" ? ("gone" as Change["op"]) : "delete";
  }
  const out: Change[] = [];
  for (const c of byRow.values()) {
    if ((c.op as string) === "gone") continue;
    if (c.op !== "delete") c.after = conn.query<Row, [number]>(`SELECT * FROM main.${q(c.table)} WHERE rowid = ?`).get(c.rowid) ?? undefined;
    if (c.op === "update" && c.before && c.after && JSON.stringify(c.before) === JSON.stringify(c.after)) continue;
    c.element = elementOf(c.table, c.after ?? c.before);
    out.push(c);
  }
  return out;
}

/** A statement with the column `values` quoted where it is a name (t.values, or followed by , FROM ) = LIKE IN IS AS), strings left as they are. */
export function quoteValues(sql: string) {
  return sql
    .split(/('(?:[^']|'')*')/)
    .map((part, i) => (i % 2 ? part : part.replace(/(\b\w+)\.values\b/gi, '$1."values"').replace(/(^|[\s,(])values(?=\s*(?:,|\)|$|=|<>|\bFROM\b|\bLIKE\b|\bIN\b|\bIS\b|\bAS\b|\bNOT\b))/gi, '$1"values"')))
    .join("");
}

/**
 * Runs statements in one transaction as a user: reads return their rows; writes are checked (scope, then each
 * element's checks) and kept, then the elements' effects run (a failure undoes the batch).
 */
export async function runSql(statements: string[], o: SqlOptions): Promise<SqlResult> {
  const c = connectionOf(o.userId);
  const conn = c.conn;
  const rawAllowed = new Set([...c.raw].map((t) => t.toLowerCase()));
  const maxRows = o.maxRows ?? 200;
  const results: StatementResult[] = [];
  const batch = crypto.randomUUID();
  const ctx: HookContext = { userId: o.userId, conversationId: o.conversationId, batch, status: o.status, effect: o.effect, browser: o.browser };
  let changes: Change[] = [];
  const warnings: string[] = [];
  conn.exec("BEGIN IMMEDIATE");
  try {
    conn.exec("DELETE FROM _change");
    for (const s of statements.map((x) => x.trim().replace(/;\s*$/, "")).filter(Boolean)) {
      checkStatement(s, rawAllowed);
      let stmt;
      try {
        stmt = conn.query(s);
      } catch (e) {
        // The column "values" (filters) written bare: SQLite reads the keyword. Quoted, the statement is run as meant.
        const quoted = /near "values": syntax error/i.test((e as Error).message) ? quoteValues(s) : s;
        try {
          if (quoted === s) throw e;
          stmt = conn.query(quoted);
        } catch {
          throw Object.assign(new Error(`${(e as Error).message} — in: ${s.slice(0, 300)}`), { statement: s });
        }
      }
      if (stmt.readonly) {
        const all = stmt.all() as Row[];
        results.push({ sql: s, columns: stmt.columnNames, rows: all.slice(0, maxRows), truncated: all.length > maxRows ? all.length - maxRows : undefined });
      } else {
        if (!o.writable.length) throw new Error("Nothing can be changed here: this assistant only reads.");
        try {
          // Rows written through the views are counted by the change log (a view's own count stays 0).
          const count = () => conn.query<{ n: number }, []>("SELECT count(*) AS n FROM _change").get()!.n;
          const before = count();
          stmt.run();
          results.push({ sql: s, changes: count() - before });
        } catch (e) {
          throw new Error(`${(e as Error).message} — in: ${s.slice(0, 300)}`);
        }
      }
    }
    changes = collect(conn);
    inUse(changes);
    const created = createdBy(changes);
    const gone = removedRows(changes);
    for (const ch of changes) {
      const why = allowed(conn, ch, o.writable, o.userId, created, gone);
      if (why) throw new Error(`Not allowed: ${why}. Nothing was changed.`);
    }
    // Each element's checks, on this connection (they see the batch); they may complete rows (names, defaults).
    for (const kind of new Set(changes.map((x) => x.element?.kind).filter(Boolean) as ElementKind[]))
      for (const h of hooks.get(kind) ?? []) warnings.push(...(h.check?.(conn, changes.filter((x) => x.element?.kind === kind), ctx) ?? []));
    if (changes.length) changes = collect(conn);
    conn.exec("COMMIT");
  } catch (e) {
    conn.exec("ROLLBACK");
    throw e;
  }
  if (!changes.length) return { results, changes, warnings, notes: [] };
  keepBatch(batch, o.conversationId, changes);
  touch(changes);
  const notes: string[] = [];
  try {
    for (const kind of new Set(changes.map((x) => x.element?.kind).filter(Boolean) as ElementKind[]))
      for (const h of hooks.get(kind) ?? []) {
        const n = await h.apply?.(changes.filter((x) => x.element?.kind === kind), ctx);
        if (n) notes.push(n);
      }
  } catch (e) {
    undoBatch(batch);
    throw new Error(`${e instanceof Error ? e.message : String(e)} — the change was undone.`);
  }
  return { results, changes, batch, warnings, notes };
}

/** The top elements changed: their updated_at set to now. */
function touch(changes: Change[]) {
  for (const kind of ["report", "presentation", "analysis"] as const) {
    const ids = [...new Set(changes.filter((c) => c.element?.kind === kind).map((c) => c.element!.id))];
    for (const id of ids) mainRun(`UPDATE ${kind} SET updated_at = CURRENT_TIMESTAMP WHERE id = ?`, id);
  }
}

function keepBatch(batch: string, conversationId: string | undefined, changes: Change[]) {
  const insert = sqlite.query("INSERT INTO change (conversation_id, batch, table_name, row_id, op, before, after) VALUES (?, ?, ?, ?, ?, ?, ?)");
  sqlite.transaction(() => {
    for (const c of changes) insert.run(conversationId ?? null, batch, c.table, String(c.rowid), c.op, c.before ? JSON.stringify(c.before) : null, c.after ? JSON.stringify(c.after) : null);
  })();
}

/** Puts a batch back as it was (rows inserted removed, changed restored, removed inserted again). */
export function undoBatch(batch: string) {
  const list = mainRows<{ table_name: string; row_id: string; op: string; before: string | null }>("SELECT table_name, row_id, op, before FROM change WHERE batch = ? ORDER BY id DESC", batch);
  if (!list.length) return 0;
  sqlite.transaction(() => {
    sqlite.exec("PRAGMA defer_foreign_keys = ON");
    // Removed rows come back parents first (they were noted children first by the cascade): inserts go in reverse order.
    for (const c of list.filter((x) => x.op === "insert")) sqlite.query(`DELETE FROM ${q(c.table_name)} WHERE rowid = ?`).run(Number(c.row_id));
    for (const c of list.filter((x) => x.op === "update")) {
      const b = JSON.parse(c.before!) as Row;
      const cols = Object.keys(b);
      sqlite.query(`UPDATE ${q(c.table_name)} SET ${cols.map((k) => `${q(k)} = ?`).join(", ")} WHERE rowid = ?`).run(...cols.map((k) => b[k]), Number(c.row_id));
    }
    for (const c of [...list.filter((x) => x.op === "delete")].reverse()) {
      const b = JSON.parse(c.before!) as Row;
      const cols = Object.keys(b);
      sqlite.query(`INSERT OR REPLACE INTO ${q(c.table_name)} (${cols.map(q).join(", ")}) VALUES (${cols.map(() => "?").join(", ")})`).run(...cols.map((k) => b[k]));
    }
    sqlite.query("DELETE FROM change WHERE batch = ?").run(batch);
  })();
  return list.length;
}

/** Undoes a batch, then the elements it touched follow (the report written again, slides and tables drawn again). */
export async function undoWithEffects(batch: string, ctx: Omit<HookContext, "batch">) {
  const list = mainRows<{ table_name: string; row_id: string; op: Change["op"]; before: string | null; after: string | null }>("SELECT table_name, row_id, op, before, after FROM change WHERE batch = ? ORDER BY id", batch);
  const inverse: Change[] = list.map((c) => {
    const before = c.after ? (JSON.parse(c.after) as Row) : undefined;
    const after = c.before ? (JSON.parse(c.before) as Row) : undefined;
    const op: Change["op"] = c.op === "insert" ? "delete" : c.op === "delete" ? "insert" : "update";
    return { table: c.table_name, rowid: Number(c.row_id), op, before, after, element: elementOf(c.table_name, after ?? before) };
  });
  const n = undoBatch(batch);
  const notes: string[] = [];
  for (const kind of new Set(inverse.map((x) => x.element?.kind).filter(Boolean) as ElementKind[]))
    for (const h of hooks.get(kind) ?? []) {
      const note = await h.apply?.(inverse.filter((x) => x.element?.kind === kind), { ...ctx, batch }).catch((e) => `Not followed: ${e instanceof Error ? e.message : e}`);
      if (note) notes.push(note);
    }
  return { rows: n, notes };
}

/** The last batch of a conversation (for "undo the last change"). */
export const lastBatch = (conversationId: string) => mainRows<{ batch: string }>("SELECT batch FROM change WHERE conversation_id = ? ORDER BY id DESC LIMIT 1", conversationId)[0]?.batch;

/* ------------------------------------- As text ------------------------------------- */

const cell = (v: unknown, max: number) => {
  if (v === null || v === undefined) return "NULL";
  const s = typeof v === "string" ? v : typeof v === "object" ? JSON.stringify(v) : String(v);
  const one = s.replace(/\r?\n/g, "\\n").replace(/\|/g, "\\|");
  return one.length > max ? `${one.slice(0, max)}…(+${one.length - max} chars)` : one;
};

/** A document's text is not read through SQL (it would fill the conversation): read_document gives it by parts. */
const DOC_CHARS = 2_000;
const oneCell = (col: string, v: unknown) => {
  if (v === null || v === undefined) return "NULL";
  const s = typeof v === "string" ? v : JSON.stringify(v);
  return col === "markdown" && s.length > DOC_CHARS ? `${s.slice(0, DOC_CHARS)}…(+${s.length - DOC_CHARS} chars: a document is read with read_document / search_documents)` : s;
};

/** A result as the AI reads it: a table per SELECT (a single row's cells whole, but a document's markdown: read_document), changes counted. */
export function resultText(r: SqlResult) {
  const out: string[] = [];
  r.results.forEach((x, i) => {
    const head = r.results.length > 1 ? `#${i + 1} ` : "";
    if (x.error) out.push(`${head}ERROR: ${x.error}`);
    else if (x.rows) {
      if (!x.rows.length) out.push(`${head}(no rows)`);
      else if (x.rows.length === 1 && x.columns!.length <= 40) {
        out.push(`${head}1 row:\n${x.columns!.map((col) => `${col}: ${oneCell(col, x.rows![0][col])}`).join("\n")}`);
      } else {
        const lines = [`| ${x.columns!.join(" | ")} |`, ...x.rows.map((row) => `| ${x.columns!.map((col) => cell(row[col], 400)).join(" | ")} |`)];
        out.push(`${head}${x.rows.length} rows${x.truncated ? ` (+${x.truncated} more: add LIMIT / WHERE)` : ""}:\n${lines.join("\n")}`);
      }
    } else out.push(`${head}${x.changes} row(s) affected`);
  });
  if (r.changes.length) {
    const by = new Map<string, { insert: number[]; update: number[]; delete: number[] }>();
    for (const c of r.changes) {
      const e = by.get(c.table) ?? { insert: [], update: [], delete: [] };
      e[c.op].push((c.after ?? c.before)?.id ?? c.rowid);
      by.set(c.table, e);
    }
    const parts = [...by].map(([t, e]) => [e.insert.length && `inserted ${t} id ${e.insert.slice(0, 30).join(", ")}${e.insert.length > 30 ? "…" : ""}`, e.update.length && `updated ${e.update.length} ${t}`, e.delete.length && `deleted ${e.delete.length} ${t}`].filter(Boolean).join("; "));
    out.push(`Kept: ${parts.join("; ")}.`);
  }
  if (r.warnings.length) out.push(`Warnings: ${r.warnings.join("; ")}`);
  out.push(...r.notes);
  return out.join("\n\n");
}
