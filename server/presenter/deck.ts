/**
 * A presentation's slides as the slide engine draws them (shared/slides.ts): each slide's markdown under its layout's
 * key, its Power BI views as links — in the layout's slots (`powerbi`, `powerbi2`…) or placed freely (`@view` lines) —
 * each link carrying its page, visual and filters. The layouts used come from their rows. PowerPoint, PDF and the
 * pictures the AI looks at are made from this (server/slides/render.ts).
 */
import { join } from "node:path";
import { reportUrl, withFilters, type ViewFilter } from "@shared/links";
import type { Template } from "@shared/slides";
import { DATA_DIR } from "../settings";
import { row, rows } from "../db";
import { templateOfRows } from "../db/layouts";

/** Pictures of layouts (`layout:<file>`), e.g. those read from a PowerPoint. */
export const MEDIA = join(DATA_DIR, "layouts");
export function layoutMedia(name: string) {
  const safe = name.replace(/[^\w.-]/g, "");
  const file = Bun.file(join(MEDIA, safe));
  return safe && file.size ? file : undefined;
}

type SlideRow = { id: number; position: number; layout_id: number | null; markdown: string; fields: string | null; hidden: number };
type ViewRow = { id: number; slide_id: number; report_id: number; page_name: string | null; visual_name: string | null; slot: string | null; x: number | null; y: number | null; w: number | null; h: number | null; position: number };

/** A layout's template (the engine's form) by its row id. */
export function layoutTemplate(id: number): Template | undefined {
  const l = row<Record<string, any>>("SELECT * FROM layout WHERE id = ?", id);
  if (!l) return undefined;
  return templateOfRows(l as any, rows("SELECT * FROM layout_element WHERE layout_id = ? ORDER BY position, id", id) as any);
}

/** The link of a view: its report's page (or visual), with its filters. */
export function viewUrl(v: Pick<ViewRow, "id" | "report_id" | "page_name" | "visual_name">) {
  const r = row<{ pbi_id: string; workspace_id: string | null; app_id: string | null }>("SELECT pbi_id, workspace_id, app_id FROM report WHERE id = ?", v.report_id);
  if (!r?.pbi_id) throw new Error(`slide_visual ${v.id}: report ${v.report_id} has no Power BI id`);
  const page = v.page_name ?? row<{ name: string }>("SELECT name FROM page WHERE report_id = ? ORDER BY position LIMIT 1", v.report_id)?.name;
  const base = `${reportUrl({ id: r.pbi_id, groupId: r.workspace_id ?? undefined, appId: r.app_id ?? undefined })}${page ? `/${page}${v.visual_name ? `/${v.visual_name}` : ""}` : ""}`;
  const filters = rows<{ field: string; operator: string; values: string | null }>("SELECT field, operator, \"values\" FROM slide_visual_filter WHERE slide_visual_id = ? ORDER BY id", v.id).map((f): ViewFilter => {
    const m = f.field.trim().replace(/^(\w+)\[/, "'$1'[").match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
    if (!m) throw new Error(`slide_visual_filter on ${f.field}: write the field as 'Table'[Column]`);
    let values: unknown[] = [];
    try {
      values = f.values ? JSON.parse(f.values) : [];
    } catch {
      throw new Error(`slide_visual_filter values must be a JSON list: ${f.values}`);
    }
    return { table: m[1].replace(/''/g, "'"), column: m[2], operator: f.operator, values: Array.isArray(values) ? values : [values] };
  });
  return withFilters(base, filters);
}

/** One slide as a markdown block of the engine (its layout's key, fields, content, views). */
export function slideBlock(s: SlideRow, keyOf: (layoutId: number | null) => string) {
  const views = rows<ViewRow>("SELECT * FROM slide_visual WHERE slide_id = ? ORDER BY position, id", s.id);
  const lines = [`template: ${keyOf(s.layout_id)}`, ...(s.fields ?? "").split("\n").map((l) => l.trim()).filter((l) => /^[A-Za-z][\w-]*\s*:/.test(l))];
  const slotted = views.filter((v) => v.x === null || v.y === null || v.w === null || v.h === null);
  // Slot views in their slots' order: powerbi, powerbi2…
  const slotIndex = (v: ViewRow) => Number(v.slot?.match(/(\d+)$/)?.[1] ?? 1);
  const links = slotted.sort((a, b) => slotIndex(a) - slotIndex(b) || a.position - b.position).map(viewUrl);
  const free = views.filter((v) => !slotted.includes(v)).map((v) => `@view ${v.x},${v.y},${v.w},${v.h} ${viewUrl(v)}`);
  return [...lines, "", s.markdown.trim(), ...links, ...free].join("\n");
}

/** A presentation as the engine takes it: markdown blocks and the layouts they use. */
export function presentationDeck(presentationId: number, o: { slides?: number[]; withHidden?: boolean } = {}) {
  const p = row<{ title: string }>("SELECT title FROM presentation WHERE id = ?", presentationId);
  if (!p) throw new Error(`No presentation ${presentationId}`);
  let slides = rows<SlideRow>("SELECT * FROM slide WHERE presentation_id = ? ORDER BY position, id", presentationId);
  if (!o.withHidden) slides = slides.filter((s) => !s.hidden);
  if (o.slides) slides = slides.filter((s) => o.slides!.includes(s.id));
  const templates = new Map<number, Template>();
  const fallback = row<{ id: number }>("SELECT id FROM layout WHERE key = 'content' AND builtin = 1")?.id ?? row<{ id: number }>("SELECT id FROM layout ORDER BY id LIMIT 1")?.id ?? null;
  const keyOf = (id: number | null) => {
    const lid = id ?? fallback;
    if (lid === null) return "content";
    if (!templates.has(lid)) {
      const t = layoutTemplate(lid);
      if (t) templates.set(lid, { ...t, id: `L${lid}` });
    }
    return `L${lid}`;
  };
  const blocks = slides.map((s) => slideBlock(s, keyOf));
  return { title: p.title, markdown: blocks.join("\n\n---\n\n"), templates: [...templates.values()], slides: slides.map((s) => s.id) };
}
