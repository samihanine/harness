/**
 * Presentations and layouts changed in SQL. Checks: a slide's layout must be one the user sees; a Power BI view must
 * name a report the user sees, a page and a visual it has, a slot of the slide's layout (or a place in inches); its
 * filters' columns are checked against the report's model; layout elements must have valid JSON options. Effects: the
 * screen draws the slides again.
 */
import type { Database } from "bun:sqlite";
import { onChange, type Change } from "../db/sql";
import { reportModel } from "./report";

const one = <T>(conn: Database, sqlText: string, ...p: any[]) => (conn.query(sqlText).get(...p) as T | null) ?? undefined;
const all = <T>(conn: Database, sqlText: string, ...p: any[]) => conn.query(sqlText).all(...p) as T[];

function checkViews(conn: Database, changes: Change[]) {
  const warnings: string[] = [];
  for (const c of changes.filter((x) => x.after && (x.table === "slide_visual" || x.table === "slide_visual_filter" || x.table === "slide"))) {
    const a = c.after!;
    if (c.table === "slide") {
      if (a.layout_id && !one(conn, "SELECT 1 FROM layout WHERE id = ?", a.layout_id)) throw new Error(`slide ${a.id}: no layout ${a.layout_id} (SELECT id, key, name, description FROM layout).`);
      continue;
    }
    const view = c.table === "slide_visual" ? a : one<Record<string, any>>(conn, "SELECT * FROM main.slide_visual WHERE id = ?", a.slide_visual_id);
    if (!view) continue;
    const slide = one<{ presentation_id: number; layout_id: number | null }>(conn, "SELECT presentation_id, layout_id FROM main.slide WHERE id = ?", view.slide_id);
    if (!slide || slide.presentation_id !== view.presentation_id) throw new Error(`slide_visual ${view.id}: slide ${view.slide_id} is not in presentation ${view.presentation_id}.`);
    // The report: one the user sees (the temp view `report` shows only those).
    const report = one<{ id: number; name: string; dataset_id: number | null }>(conn, "SELECT id, name, dataset_id FROM report WHERE id = ?", view.report_id);
    if (!report) throw new Error(`slide_visual ${view.id}: no report ${view.report_id} (SELECT id, name FROM report).`);
    if (c.table === "slide_visual") {
      const pages = all<{ id: number; name: string; display_name: string }>(conn, "SELECT id, name, display_name FROM main.page WHERE report_id = ? ORDER BY position", report.id);
      const page = view.page_name ? pages.find((p) => p.name === view.page_name) : pages[0];
      if (view.page_name && !page) {
        const byTitle = pages.find((p) => p.display_name.toLowerCase() === String(view.page_name).toLowerCase());
        throw new Error(`slide_visual ${view.id}: report ${report.id} has no page named ${view.page_name}${byTitle ? ` (its display name "${byTitle.display_name}" is page name ${byTitle.name})` : ""}. Pages: ${pages.map((p) => `${p.name} "${p.display_name}"`).join(", ")}.`);
      }
      if (view.visual_name && page) {
        const visuals = all<{ name: string; title: string | null; type: string }>(conn, "SELECT name, title, type FROM main.visual WHERE page_id = ?", page.id);
        if (!visuals.some((v) => v.name === view.visual_name)) {
          const byTitle = visuals.find((v) => (v.title ?? "").toLowerCase() === String(view.visual_name).toLowerCase());
          throw new Error(`slide_visual ${view.id}: page "${page.display_name}" has no visual named ${view.visual_name}${byTitle ? ` ("${byTitle.title}" is visual name ${byTitle.name})` : ""}. Visuals: ${visuals.filter((v) => v.type !== "group").map((v) => `${v.name} ${v.type} "${v.title ?? ""}"`).slice(0, 30).join(", ")}.`);
        }
      }
      const placed = [view.x, view.y, view.w, view.h].every((n) => n !== null && n !== undefined);
      if (!placed) {
        const slot = view.slot ?? "powerbi";
        const slots = slide.layout_id ? all<{ slot: string | null }>(conn, "SELECT slot FROM main.layout_element WHERE layout_id = ? AND type IN ('powerbi', 'view')", slide.layout_id).map((r) => r.slot ?? "powerbi") : ["powerbi"];
        if (!slots.includes(slot)) throw new Error(`slide_visual ${view.id}: the slide's layout has no Power BI slot "${slot}"${slots.length ? ` (its slots: ${slots.join(", ")})` : " (it has none)"}: give x, y, w, h in inches (slide 13.333 × 7.5) to place it freely, or change the slide's layout.`);
      } else if (view.x < 0 || view.y < 0 || view.x + view.w > 13.4 || view.y + view.h > 7.6) warnings.push(`slide_visual ${view.id} goes off the slide (13.333 × 7.5 inches)`);
    } else {
      const info = reportModel(report.dataset_id);
      const m = String(a.field).trim().replace(/^(\w+)\[/, "'$1'[").match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
      if (!m) throw new Error(`slide_visual_filter ${a.id}: write the field as 'Table'[Column], got ${a.field}`);
      const table = info?.tables.find((t) => t.name === m[1].replace(/''/g, "'"));
      if (info && !table) throw new Error(`slide_visual_filter ${a.id}: the report's model has no table '${m[1]}'.`);
      if (table && !table.columns.some((x) => x.name === m[2])) throw new Error(`slide_visual_filter ${a.id}: no column [${m[2]}] in '${table.name}' (columns: ${table.columns.map((x) => x.name).slice(0, 40).join(", ")}).`);
      try {
        if (a.values && !Array.isArray(JSON.parse(a.values))) throw 0;
      } catch {
        throw new Error(`slide_visual_filter ${a.id}: values must be a JSON list, e.g. ["France"], got ${a.values}`);
      }
    }
  }
  return warnings;
}

onChange("presentation", {
  check: (conn, changes) => checkViews(conn, changes),
  apply: async (changes, ctx) => {
    const ids = [...new Set(changes.map((c) => c.element!.id))];
    ctx.effect?.("presentation", { ids });
  },
});

onChange("layout", {
  check: (conn, changes) => {
    for (const c of changes) {
      const layoutId = c.table === "layout" ? (c.after ?? c.before)!.id : (c.after ?? c.before)!.layout_id;
      const l = one<{ builtin: number; owner_id: number | null }>(conn, "SELECT builtin, owner_id FROM main.layout WHERE id = ?", layoutId);
      if (l?.builtin) throw new Error(`layout ${layoutId} is built in: copy it (a new layout and its elements) to change it.`);
      const a = c.after;
      if (c.table === "layout_element" && a) {
        if (a.options) {
          try {
            JSON.parse(a.options);
          } catch {
            throw new Error(`layout_element ${a.id}: options must be JSON, got ${String(a.options).slice(0, 80)}`);
          }
        }
        if (a.parent_id && !one(conn, "SELECT 1 FROM main.layout_element WHERE id = ? AND layout_id = ? AND type = 'items'", a.parent_id, a.layout_id)) throw new Error(`layout_element ${a.id}: parent ${a.parent_id} must be an items element of the same layout.`);
      }
      if (c.table === "layout" && a && one(conn, "SELECT 1 FROM main.layout WHERE key = ? AND id <> ? AND (public = 1 OR owner_id = ?)", a.key, a.id, a.owner_id)) throw new Error(`layout key "${a.key}" is already used: choose another.`);
    }
  },
  apply: async (changes, ctx) => void ctx.effect?.("layout", { ids: [...new Set(changes.map((c) => c.element!.id))] }),
});
