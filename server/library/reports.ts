/**
 * Reports as rows. A report added by link is read with the best the user's rights allow: its definition (PBIR, or the
 * old format shown as PBIR) gives everything — pages, visuals with fields and formats, filters, bookmarks, report
 * measures (`detail` "definition"); else a hidden embed gives its pages and visuals (`detail` "embed": view only).
 * Builder reports (`kind` "pbix") have no rows: they are folders of PBIR files (server/folders).
 */
import type { Database } from "bun:sqlite";
import { parseLink } from "@shared/links";
import type { Ref } from "@shared/types";
import { anyReportDefinition, decode, type Part } from "../pbi/definitions";
import { isLegacy, legacyToPbir } from "../pbi/legacy";
import { project, type ReportRows } from "../pbi/rows";
import { resolveReport } from "../pbi/resolve";
import { embeddedStructure } from "../capture/browser";
import { currentUserId, row, rows, run, sqlite } from "../db";
import { addDataset, datasetByPbi } from "./datasets";

export type ReportRow = { id: number; name: string; description: string | null; url: string | null; kind: "library" | "pbix"; detail: "definition" | "embed"; format: string | null; pbi_id: string | null; workspace_id: string | null; app_id: string | null; dataset_id: number | null; pbi_dataset_id: string | null; pbi_dataset_workspace_id: string | null; file_id: string | null; live: number | null; theme: string | null; owner_id: number | null; public: number; refreshed_at: string | null; folder?: string | null; folder_place?: "browser" | "server" | null };

export const reportRow = (id: number) => row<ReportRow>("SELECT * FROM report WHERE id = ?", id);
export const reportRef = (r: Pick<ReportRow, "pbi_id" | "workspace_id" | "app_id">): Ref => ({ id: r.pbi_id ?? "", groupId: r.workspace_id ?? undefined, appId: r.app_id ?? undefined });
export const reportByPbi = (pbiId: string) => row<ReportRow>("SELECT * FROM report WHERE pbi_id = ? AND kind = 'library' AND (public = 1 OR owner_id = ?) ORDER BY id LIMIT 1", pbiId, currentUserId());

/** A report's definition read as PBIR (the old format converted), with its format. */
export async function readDefinition(ref: Ref): Promise<{ parts: Part[]; format: "PBIR" | "PBIR-Legacy" }> {
  const parts = await anyReportDefinition(ref);
  if (isLegacy(parts)) return { parts: legacyToPbir(parts).parts, format: "PBIR-Legacy" };
  return { parts, format: "PBIR" };
}

/** Adds a report by its link: returns its row id (the existing one when already there). Its model is added too when readable. */
export async function addReport(link: string, o: { description?: string; public?: boolean } = {}): Promise<number> {
  const l = parseLink(link);
  const ref: Ref = { id: l?.report ?? l?.bare ?? "", groupId: l?.groupId, appId: l?.appId };
  if (!/^[0-9a-f-]{36}$/i.test(ref.id)) throw new Error("Not a report link: open the report in Power BI and copy its address.");
  const known = reportByPbi(ref.id);
  if (known) return known.id;
  const meta = await resolveReport(ref);
  const id = sqlite
    .query<{ id: number }, any[]>("INSERT INTO report (name, description, url, kind, detail, pbi_id, workspace_id, app_id, pbi_dataset_id, pbi_dataset_workspace_id, owner_id, public) VALUES (?, ?, ?, 'library', 'embed', ?, ?, ?, ?, ?, ?, ?) RETURNING id")
    .get(meta.name, o.description ?? null, link, meta.id, meta.groupId ?? null, meta.appId ?? null, meta.datasetId ?? null, meta.datasetGroupId ?? null, currentUserId(), o.public === false ? 0 : 1)!.id;
  try {
    await readReport(id);
  } catch (e) {
    run("DELETE FROM report WHERE id = ?", id);
    throw e;
  }
  return id;
}

/** Reads a report again from Power BI: its rows replaced (its name and description kept). */
export async function readReport(id: number) {
  const r = reportRow(id);
  if (!r) throw new Error(`No report ${id}`);
  if (r.kind === "pbix") throw new Error("A Builder report is its folder's files: open it in the Builder.");
  const ref = reportRef(r);
  // Its model: the library's, else added (a model the user cannot read leaves the report without one).
  if (r.pbi_dataset_id && !r.dataset_id) {
    const d = datasetByPbi(r.pbi_dataset_id)?.id ?? (await addDataset("", { ref: { id: r.pbi_dataset_id, groupId: r.pbi_dataset_workspace_id ?? undefined } }).catch(() => undefined));
    if (d) run("UPDATE report SET dataset_id = ? WHERE id = ?", d, id);
  }
  try {
    const { parts, format } = await readDefinition(ref);
    writeReportRows(id, project(parts));
    run("UPDATE report SET detail = 'definition', format = ?, refreshed_at = CURRENT_TIMESTAMP WHERE id = ?", format, id);
  } catch (definitionError) {
    // No definition (view rights, sensitivity label): what an embed shows.
    let s;
    try {
      s = await embeddedStructure(ref);
    } catch (e) {
      throw new Error(`The report cannot be read: ${(definitionError as Error).message}; nor embedded: ${(e as Error).message}`);
    }
    writeReportRows(id, embedRows(s));
    run("UPDATE report SET detail = 'embed', format = NULL, refreshed_at = CURRENT_TIMESTAMP WHERE id = ?", id);
  }
}

/** A filter as the embed gives it (powerbi-client's model, and its description). */
type EmbedFilter = { field: string; type: string; selection?: string; model?: any };

const COMPARE: Record<string, string> = { Is: "=", IsNot: "<>", LessThan: "<", LessThanOrEqual: "<=", GreaterThan: ">", GreaterThanOrEqual: ">=", Contains: "contains", DoesNotContain: "not contains", StartsWith: "starts with", IsBlank: "is blank", IsNotBlank: "is not blank" };
const UNITS = ["days", "weeks", "calendar weeks", "months", "calendar months", "years", "calendar years", "minutes", "hours"];

/** A filter of the embed as columns of `filter` (operator and values as for a definition's filters; else "custom"). */
function embedFilterRow(f: EmbedFilter, field: (f: string) => string, at: { page_name?: string; visual_name?: string }, name: string | null = null): ReportRows["filters"][number] {
  const m = f.model ?? {};
  const row = (operator: string, values: unknown[]) => ({ ...at, name: name ?? m.displaySettings?.displayName ?? null, field: field(f.field), operator, values: JSON.stringify(values), hidden: !!m.displaySettings?.isHiddenInViewMode, locked: !!m.displaySettings?.isLockedInViewMode, single: m.requireSingleSelection ?? null, raw: m ? JSON.stringify(m) : null });
  // Basic: In / NotIn / All.
  if (m.filterType === 1) return m.operator === "All" || !m.values?.length ? row("in", []) : row(m.operator === "NotIn" ? "not in" : "in", m.values);
  // Advanced: one condition, or a range of two.
  if (m.filterType === 0 && Array.isArray(m.conditions)) {
    const c = m.conditions.map((x: any) => ({ op: COMPARE[x.operator], value: x.value }));
    if (c.length === 1 && c[0].op) return row(c[0].op, c[0].op.startsWith("is ") ? [] : [c[0].value]);
    if (c.length === 2 && m.logicalOperator === "And" && c[0].op === ">=" && c[1].op === "<=") return row("between", [c[0].value, c[1].value]);
  }
  // Top N.
  if (m.filterType === 5 && m.itemCount) return row(m.operator === "Bottom" ? "bottom" : "top", [m.itemCount, m.orderBy ? field(`${m.orderBy.table}[${m.orderBy.measure ?? m.orderBy.column}]`) : null]);
  // Relative date / time.
  if ((m.filterType === 4 || m.filterType === 7) && m.timeUnitsCount) return row("relative", [["last", "this", "next"][m.operator] ?? "last", m.timeUnitsCount, UNITS[m.timeUnitType] ?? m.timeUnitType]);
  return row("custom", [f.selection ?? f.type]);
}

/**
 * Rows of what an embed shows (view rights are enough): pages with their size and filters, visuals with their place,
 * title, fields by role and filters, slicers with their selection (a filter named "slicer"), the report's filters.
 * No formatting and no raw definition: an embedded report is never written back.
 */
export function embedRows(s: Awaited<ReturnType<typeof embeddedStructure>>): ReportRows {
  const out: ReportRows = { pages: [], visuals: [], fields: [], properties: [], pageProperties: [], filters: [], bookmarks: [], measures: [], parts: [] };
  // "Table[Column]" from the embed → 'Table'[Column] as everywhere else.
  const field = (f: string) => f.replace(/^(\w+\()?([^[(]+)\[/, (_m, agg, t) => `${agg ?? ""}'${t}'[`);
  s.pages.forEach((p: any, position: number) => {
    out.pages.push({ name: p.name, display_name: p.displayName, position, width: p.size?.width ?? 1280, height: p.size?.height ?? 720, hidden: !!p.hidden, display_option: null, page_type: null, raw: null });
    for (const f of (p.filters ?? []) as EmbedFilter[]) out.filters.push(embedFilterRow(f, field, { page_name: p.name }));
    (p.visuals as any[]).forEach((v, z) => {
      out.visuals.push({ page_name: p.name, name: v.name, type: v.type, title: v.title ?? null, x: v.position.x, y: v.position.y, z, width: v.position.width, height: v.position.height, tab_order: null, hidden: !!v.hidden, group_name: null, sort: null, text: null, raw: null });
      for (const [role, list] of Object.entries<string[]>(v.fields ?? {})) list.forEach((f, i) => out.fields.push({ visual_name: v.name, role, position: i, field: field(f), display_name: null, active: null, raw: null }));
      // A slicer without the authoring SDK's roles still names what it slices.
      if (!v.fields && v.slicerOn?.length) (v.slicerOn as string[]).forEach((f, i) => out.fields.push({ visual_name: v.name, role: "Values", position: i, field: field(f), display_name: null, active: null, raw: null }));
      for (const f of (v.filters ?? []) as EmbedFilter[]) out.filters.push(embedFilterRow(f, field, { page_name: p.name, visual_name: v.name }));
      for (const f of (v.selected ?? []) as EmbedFilter[]) out.filters.push(embedFilterRow(f, field, { page_name: p.name, visual_name: v.name }, "slicer"));
    });
  });
  for (const f of (s.reportFilters ?? []) as EmbedFilter[]) out.filters.push(embedFilterRow(f, field, {}));
  return out;
}

/** Replaces a report's rows (pages, visuals, fields, formats, filters, bookmarks, measures, files kept whole). */
export function writeReportRows(id: number, r: ReportRows) {
  sqlite.transaction(() => {
    for (const t of ["report_measure", "bookmark", "filter", "page_property", "visual_property", "visual_field", "visual", "page", "report_part"]) run(`DELETE FROM ${t} WHERE report_id = ?`, id);
    const page = sqlite.query<{ id: number }, any[]>("INSERT INTO page (report_id, name, display_name, position, width, height, hidden, display_option, page_type, raw) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id");
    const visual = sqlite.query<{ id: number }, any[]>("INSERT INTO visual (report_id, page_id, name, type, title, x, y, z, width, height, tab_order, hidden, group_name, sort, text, raw) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id");
    const b = (v: boolean | null | undefined) => (v === null || v === undefined ? null : v ? 1 : 0);
    const pageIds = new Map<string, number>();
    for (const p of r.pages) pageIds.set(p.name, page.get(id, p.name, p.display_name, p.position, p.width, p.height, b(p.hidden), p.display_option, p.page_type, p.raw)!.id);
    const visualIds = new Map<string, number>();
    for (const v of r.visuals) {
      const pid = pageIds.get(v.page_name!);
      if (!pid) continue;
      visualIds.set(v.name!, visual.get(id, pid, v.name, v.type, v.title, v.x, v.y, v.z, v.width, v.height, v.tab_order, b(v.hidden), v.group_name, v.sort, v.text, v.raw)!.id);
    }
    const field = sqlite.query("INSERT INTO visual_field (report_id, visual_id, role, position, field, display_name, active, raw) VALUES (?, ?, ?, ?, ?, ?, ?, ?)");
    for (const f of r.fields) {
      const vid = visualIds.get(f.visual_name!);
      if (vid) field.run(id, vid, f.role, f.position, f.field, f.display_name, b(f.active), f.raw);
    }
    const prop = sqlite.query("INSERT INTO visual_property (report_id, visual_id, container, object, selector, property, value) VALUES (?, ?, ?, ?, ?, ?, ?)");
    for (const p of r.properties) {
      const vid = visualIds.get(p.visual_name!);
      if (vid) prop.run(id, vid, p.container, p.object, p.selector, p.property, p.value);
    }
    const pageProp = sqlite.query("INSERT INTO page_property (report_id, page_id, object, selector, property, value) VALUES (?, ?, ?, ?, ?, ?)");
    for (const p of r.pageProperties) {
      const pid = pageIds.get(p.page_name!);
      if (pid) pageProp.run(id, pid, p.object, p.selector, p.property, p.value);
    }
    const filter = sqlite.query("INSERT INTO filter (report_id, page_id, visual_id, name, field, operator, \"values\", hidden, locked, single, raw) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)");
    for (const f of r.filters) {
      const vid = f.visual_name ? visualIds.get(f.visual_name) : null;
      const pid = f.page_name ? pageIds.get(f.page_name) : null;
      if ((f.visual_name && !vid) || (f.page_name && !pid)) continue;
      filter.run(id, pid ?? null, vid ?? null, f.name, f.field, f.operator, f.values, b(f.hidden), b(f.locked), b(f.single), f.raw);
    }
    const bookmark = sqlite.query("INSERT INTO bookmark (report_id, name, display_name, position, group_name, page_name, hidden_visuals, visuals, apply_data, apply_display, apply_page, raw) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)");
    for (const x of r.bookmarks) bookmark.run(id, x.name, x.display_name, x.position, x.group_name, x.page_name, x.hidden_visuals, x.visuals, b(x.apply_data), b(x.apply_display), b(x.apply_page), x.raw);
    const measure = sqlite.query("INSERT INTO report_measure (report_id, table_name, name, expression, data_type, format, description) VALUES (?, ?, ?, ?, ?, ?, ?)");
    for (const m of r.measures) measure.run(id, m.table_name, m.name, m.expression, m.data_type, m.format, m.description);
    const part = sqlite.query("INSERT INTO report_part (report_id, path, payload) VALUES (?, ?, ?)");
    for (const p of r.parts) part.run(id, p.path, p.payload);
    run("UPDATE report SET theme = ? WHERE id = ?", r.theme ?? null, id);
  })();
}

/** A report's rows as the generator takes them (ids kept: rows refer to each other by id). */
export function loadReportRows(id: number, conn?: Database): ReportRows {
  // On a user's connection (in a transaction being checked), the real tables (not the views without `raw`).
  const read = <T>(sqlText: string, ...p: any[]) => (conn ? (conn.query(sqlText.replace(/ FROM (\w+)/, " FROM main.$1")).all(...p) as T[]) : rows<T>(sqlText, ...p));
  const all = <T>(table: string, order = "id") => read<T>(`SELECT * FROM ${table} WHERE report_id = ? ORDER BY ${order}`, id);
  const pages = all<any>("page", "position, id");
  const visuals = all<any>("visual");
  const pageName = new Map(pages.map((p) => [p.id, p.name]));
  return {
    pages,
    visuals: visuals.map((v) => ({ ...v, page_name: pageName.get(v.page_id) })),
    fields: all("visual_field"),
    properties: all("visual_property"),
    pageProperties: all("page_property"),
    filters: all("filter"),
    bookmarks: all("bookmark", "position, id"),
    measures: all("report_measure"),
    parts: read<{ path: string; payload: string }>("SELECT path, payload FROM report_part WHERE report_id = ?", id).map((p) => ({ ...p, payloadType: "InlineBase64" })),
    theme: read<{ theme: string | null }>("SELECT theme FROM report WHERE id = ?", id)[0]?.theme ?? undefined,
  };
}

/** The text of a kept part (report.json…). */
export const partOf = (id: number, path: string) => {
  const p = row<{ payload: string }>("SELECT payload FROM report_part WHERE report_id = ? AND path = ?", id, path);
  return p ? decode(p.payload) : undefined;
};
