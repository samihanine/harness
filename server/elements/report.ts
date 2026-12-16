/**
 * Reports' rows changed in SQL. Checks (in the transaction): a library report is read only (its name and description
 * aside); new pages and visuals get their Power BI names; the whole definition is generated from the rows — every
 * field resolved against the model's rows and the report's measures, every format value against Power BI's catalog —
 * and any row that cannot be written refuses the batch with the reason. Effects: a Builder report (`kind` pbix) is
 * written back to Power BI (its .pbix with the new definition imported over its private copy) in the background; the
 * screen reloads when it is done; a failure is said on the next call.
 */
import type { Database } from "bun:sqlite";
import { existsSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { DATA_DIR } from "../settings";
import { onChange, type Change } from "../db/sql";
import { row, rows } from "../db";
import { generate, resolverOf, type ReportRows } from "../pbi/rows";
import { newName } from "../pbi/visual-spec";
import { layoutProblems } from "../pbi/layout";
import { partText, type Part } from "../pbi/definitions";
import { importPbix, opensInDesktop, pbixParts, withDefinition, withServiceModelId } from "../pbi/pbix";
import { isLegacy, legacyToPbir, pbirToLegacy } from "../pbi/legacy";
import { loadReportRows, reportRow } from "../library/reports";
import { modelOfRows } from "../library/datasets";
import type { ModelInfo } from "../pbi/model";

/** The Builder's .pbix files (the dropped or created file, kept up to date with each change). */
export const PBIX_DIR = join(DATA_DIR, "pbix");
export const pbixFile = (reportId: number) => join(PBIX_DIR, `${reportId}.pbix`);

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
function objectsOf(type: string) {
  valueType("", "", "");
  return [...catalog!.keys()].filter((k) => k.startsWith(`${type}|`)).map((k) => k.split("|").slice(1));
}

/** Close names (typos, case) for a suggestion. */
function closest(name: string, names: string[]) {
  const n = name.toLowerCase();
  return names.filter((x) => x.toLowerCase().includes(n) || n.includes(x.toLowerCase()) || lev(x.toLowerCase(), n) <= 2).slice(0, 5);
}
function lev(a: string, b: string) {
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i, ...Array(b.length).fill(0)]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[a.length][b.length];
}

/* -------------------------------------- Generation -------------------------------------- */

/** A report's PBIR files from its rows, with the reasons rows cannot be written. */
export function reportDefinition(reportId: number, conn?: Database) {
  const read = <T>(sqlText: string, ...p: any[]) => (conn ? (conn.query(sqlText).all(...p) as T[]) : rows<T>(sqlText.replaceAll("main.", ""), ...p));
  const r = read<{ dataset_id: number | null }>("SELECT dataset_id FROM main.report WHERE id = ?", reportId)[0];
  const data = loadReportRows(reportId, conn);
  const resolver = resolverOf(reportModel(r?.dataset_id ?? null), data.measures.map((m) => ({ table: m.table_name, name: m.name })), valueType);
  return { rows: data, ...generate(data, resolver) };
}

/* ---------------------------------------- Checks ---------------------------------------- */

const STRUCTURE = new Set(["page", "visual", "visual_field", "visual_property", "page_property", "filter", "bookmark", "report_measure"]);

function check(conn: Database, changes: Change[]) {
  const warnings: string[] = [];
  const reports = new Set(changes.map((c) => Number(c.element!.id)));
  for (const reportId of reports) {
    const report = conn.query<{ kind: string; detail: string; name: string; dataset_id: number | null }, [number]>("SELECT kind, detail, name, dataset_id FROM main.report WHERE id = ?").get(reportId);
    const mine = changes.filter((c) => Number(c.element!.id) === reportId);
    const structural = mine.filter((c) => STRUCTURE.has(c.table));
    if (!report) continue; // the report itself removed
    if (structural.length && report.kind !== "pbix") throw new Error(`Report ${reportId} "${report.name}" is a library report: read only (only its name and description change). Change a Builder report.`);
    if (!structural.length) continue;
    // Rows of a part must point to the same report as their parent.
    for (const c of structural.filter((x) => x.after)) {
      const a = c.after!;
      const parent = a.visual_id ? conn.query<{ report_id: number }, [number]>("SELECT report_id FROM main.visual WHERE id = ?").get(a.visual_id) : a.page_id ? conn.query<{ report_id: number }, [number]>("SELECT report_id FROM main.page WHERE id = ?").get(a.page_id) : undefined;
      if (parent && parent.report_id !== a.report_id) throw new Error(`${c.table} row ${a.id}: report_id ${a.report_id} but its ${a.visual_id ? "visual" : "page"} is in report ${parent.report_id}.`);
    }
    // Power BI names for new pages, visuals and bookmarks; new visuals above the others.
    for (const c of structural.filter((x) => x.op === "insert" && x.after)) {
      const a = c.after!;
      if (c.table === "page" && !a.name) conn.query("UPDATE main.page SET name = ? WHERE id = ?").run(newName(), a.id);
      if (c.table === "visual") {
        if (!a.name) conn.query("UPDATE main.visual SET name = ? WHERE id = ?").run(newName(), a.id);
        if (!a.z) {
          const top = conn.query<{ z: number | null }, [number, number]>("SELECT max(z) AS z FROM main.visual WHERE page_id = ? AND id <> ?").get(a.page_id, a.id)?.z;
          if (top) conn.query("UPDATE main.visual SET z = ? WHERE id = ?").run(top + 1000, a.id);
        }
        if (!conn.query("SELECT 1 FROM main.visual_role WHERE visual_type = ? LIMIT 1").get(a.type) && !["textbox", "shape", "image", "actionButton", "group", "basicShape"].includes(a.type))
          warnings.push(`visual type "${a.type}" has no known data roles (visual_role): check the type name`);
      }
      if (c.table === "bookmark" && !a.name) conn.query("UPDATE main.bookmark SET name = ? WHERE id = ?").run(newName(), a.id);
    }
    // Format properties named as Power BI does.
    for (const c of structural.filter((x) => x.table === "visual_property" && x.after)) {
      const a = c.after!;
      const type = conn.query<{ type: string }, [number]>("SELECT type FROM main.visual WHERE id = ?").get(a.visual_id)?.type;
      if (!type || valueType(type, a.object, a.property)) continue;
      const objects = objectsOf(type);
      if (!objects.length) continue;
      const props = objects.filter(([o]) => o === a.object).map(([, p]) => p);
      if (!props.length) throw new Error(`visual_property ${a.id}: ${type} has no format object "${a.object}"${closest(a.object, [...new Set(objects.map(([o]) => o))]).length ? ` (did you mean ${closest(a.object, [...new Set(objects.map(([o]) => o))]).join(", ")}?)` : ""}. Its objects: SELECT DISTINCT object FROM format_catalog WHERE visual_type = '${type}'.`);
      throw new Error(`visual_property ${a.id}: ${type}.${a.object} has no property "${a.property}"${closest(a.property, props).length ? ` (did you mean ${closest(a.property, props).join(", ")}?)` : ""}. Its properties: ${props.slice(0, 40).join(", ")}.`);
    }
    // Everything must be writable as Power BI files.
    const { rows: data, errors } = reportDefinition(reportId, conn);
    if (errors.length) throw new Error(`Report ${reportId} cannot be written as is: ${errors.slice(0, 12).join("; ")}${errors.length > 12 ? ` (+${errors.length - 12} more)` : ""}. Nothing was changed.`);
    // Pages changed: overlaps and visuals off the page said.
    const pages = new Set(structural.map((c) => (c.table === "page" ? c.after?.id : c.after?.page_id ?? (c.after?.visual_id ? data.visuals.find((v) => v.id === c.after!.visual_id)?.page_id : undefined))).filter(Boolean));
    for (const p of data.pages.filter((x) => pages.has(x.id))) {
      const problems = layoutProblems(data.visuals.filter((v) => v.page_id === p.id && v.type !== "group").map((v) => ({ name: v.title ?? v.name ?? "", x: v.x, y: v.y, width: v.width, height: v.height, hidden: !!v.hidden, type: v.type, z: v.z })), p);
      if (problems.length) warnings.push(`page "${p.display_name}": ${problems.slice(0, 6).join("; ")}`);
    }
    const failed = pushErrors.get(reportId);
    if (failed) (warnings.push(`the previous write to Power BI failed: ${failed}`), pushErrors.delete(reportId));
  }
  return warnings;
}

/* ------------------------------------ Writing to Power BI ------------------------------------ */

const pushes = new Map<number, Promise<void>>();
const queued = new Set<number>();
const pushErrors = new Map<number, string>();

/** Waits for the report's pending write (a screenshot after a change shows it). */
export const reportWritten = async (reportId: number) => {
  while (pushes.has(reportId)) await pushes.get(reportId)!.catch(() => undefined);
  const e = pushErrors.get(reportId);
  if (e) throw new Error(`The last change could not be written to Power BI: ${e}`);
};

/** Whether a Builder report is being written to Power BI, and the last write's failure (the screen polls it). */
export const reportStatus = (reportId: number) => ({ writing: pushes.has(reportId) || queued.has(reportId), error: pushErrors.get(reportId) });

/** The .pbix of a Builder report from its rows: its file with the new definition (the old format written back as such). */
export async function reportPbix(reportId: number): Promise<Uint8Array> {
  const file = pbixFile(reportId);
  if (!existsSync(file)) throw new Error("The report's .pbix is no longer on the server: drop the file again.");
  let original: Uint8Array = new Uint8Array(await Bun.file(file).arrayBuffer());
  // A file kept without the service's model id (Power BI was slow to give it at import): mended once and kept.
  if (!(await opensInDesktop(original))) {
    const r = row<{ pbi_id: string | null }>("SELECT pbi_id FROM report WHERE id = ?", reportId);
    if (r?.pbi_id) {
      original = await withServiceModelId(original, { id: r.pbi_id });
      if (await opensInDesktop(original)) await Bun.write(file, original);
    }
    if (!(await opensInDesktop(original))) throw new Error("Power BI has not given the model's id for this report yet: without it Power BI Desktop cannot open the file (\"Invalid connection properties\"). Try again in a minute.");
  }
  const { parts, errors } = reportDefinition(reportId);
  if (errors.length) throw new Error(errors.slice(0, 6).join("; "));
  const current = await pbixParts(original);
  let out: Part[] = parts;
  if (isLegacy(current)) {
    const { parts: was, legacy } = legacyToPbir(current);
    const before = new Map(was.map((p) => [p.path, partText(p)]));
    const changed = new Set([...parts.filter((p) => before.get(p.path) !== partText(p)).map((p) => p.path), ...[...before.keys()].filter((k) => !parts.some((p) => p.path === k))]);
    out = pbirToLegacy(parts, legacy, changed);
  }
  return withDefinition(original, out);
}

/** Writes a Builder report to Power BI (one at a time per report; a change made meanwhile is written next). */
export function pushReport(reportId: number, ctx: { effect?: (name: string, data?: unknown) => void } = {}) {
  if (pushes.has(reportId)) return void queued.add(reportId);
  const job = (async () => {
    try {
      const r = reportRow(reportId);
      if (!r || r.kind !== "pbix" || !r.pbi_id) return;
      const data = await reportPbix(reportId);
      const copy = await importPbix(data, importName(r.name, reportId));
      if (copy.id !== r.pbi_id) throw new Error("Power BI made another report instead of replacing this one.");
      mkdirSync(PBIX_DIR, { recursive: true });
      await Bun.write(pbixFile(reportId), data);
      pushErrors.delete(reportId);
      ctx.effect?.("reload", { reportId });
    } catch (e) {
      pushErrors.set(reportId, e instanceof Error ? e.message : String(e));
      ctx.effect?.("report_error", { reportId, error: pushErrors.get(reportId) });
    }
  })().finally(() => {
    pushes.delete(reportId);
    if (queued.delete(reportId)) pushReport(reportId, ctx);
  });
  pushes.set(reportId, job);
}

/** The name of a Builder report's private copy in My workspace (one per report row). */
export const importName = (name: string, reportId: number) => `[Assistant] ${name.replace(/\.pbix$/i, "").slice(0, 80)} · ${reportId}`;

onChange("report", {
  check: (conn, changes) => check(conn, changes),
  apply: async (changes, ctx) => {
    const ids = [...new Set(changes.filter((c) => STRUCTURE.has(c.table)).map((c) => Number(c.element!.id)))];
    const builder = ids.filter((id) => reportRow(id)?.kind === "pbix");
    for (const id of builder) pushReport(id, ctx);
    if (builder.length) return `Report ${builder.join(", ")} is being written to Power BI (about 15 s; the screen reloads when it is done; get_page_screenshot waits for it).`;
  },
});

export type { ReportRows };
