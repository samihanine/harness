/**
 * Layouts as rows (layout, layout_element) and as the Template the slides are drawn with (shared/slides.ts): the
 * common text style and box in columns, the rarer options in `options` (JSON), repeated items' elements as children.
 */
import type { Element, Template, TextStyle } from "@shared/slides";

export type LayoutRow = { id: number; key: string; name: string; description: string | null; look: string | null; example: string | null; background: string | null; favorite: boolean; builtin: boolean };
export type ElementRow = {
  id?: number;
  layout_id?: number;
  parent_id: number | null;
  position: number;
  type: string;
  x: number;
  y: number;
  w: number;
  h: number;
  slot: string | null;
  text: string | null;
  src: string | null;
  fill: string | null;
  shape: string | null;
  font: string | null;
  size: number | null;
  color: string | null;
  bold: boolean | null;
  italic: boolean | null;
  align: string | null;
  valign: string | null;
  show_when: string | null;
  show_unless: string | null;
  options: string | null;
};

const COLUMNS = new Set(["type", "x", "y", "w", "h", "slot", "text", "src", "fill", "shape", "when", "not", "style", "item", "size", "color"]);
const STYLE_COLUMNS = new Set(["font", "size", "color", "bold", "italic", "align", "valign"]);
const clean = <T extends object>(o: T) => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined && v !== null)) as T;

/** One element (and its items' elements, after it) as rows; `parent` the index of its items element in the list. */
export function elementRows(elements: Element[]): (ElementRow & { children?: ElementRow[] })[] {
  return elements.map((e, position) => {
    const any = e as Record<string, any>;
    const style: TextStyle = any.style ?? {};
    const options: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(any)) if (!COLUMNS.has(k) && v !== undefined) options[k] = v;
    for (const [k, v] of Object.entries(style)) if (!STYLE_COLUMNS.has(k) && v !== undefined) (options.style ??= {} as Record<string, unknown>), ((options.style as Record<string, unknown>)[k] = v);
    // A table's own size and color (not a text style).
    const size = e.type === "table" ? any.size : style.size;
    const color = e.type === "table" ? any.color : style.color;
    return {
      parent_id: null,
      position,
      type: e.type,
      x: e.x,
      y: e.y,
      w: e.w,
      h: e.h,
      slot: any.slot ?? null,
      text: any.text ?? null,
      src: any.src ?? null,
      fill: any.fill ?? null,
      shape: any.shape ?? null,
      font: style.font ?? null,
      size: size ?? null,
      color: color ?? null,
      bold: style.bold ?? null,
      italic: style.italic ?? null,
      align: style.align ?? null,
      valign: style.valign ?? null,
      show_when: e.when ?? null,
      show_unless: e.not ?? null,
      options: Object.keys(options).length ? JSON.stringify(options) : null,
      ...(e.type === "items" ? { children: elementRows(e.item ?? []) } : {}),
    };
  });
}

/** Rows back to elements (children under their items element), in order. */
export function elementsOf(rows: ElementRow[]): Element[] {
  const sorted = [...rows].sort((a, b) => a.position - b.position || (a.id ?? 0) - (b.id ?? 0));
  const build = (r: ElementRow): Element => {
    const options = r.options ? (JSON.parse(r.options) as Record<string, any>) : {};
    const style = clean({ ...(options.style ?? {}), font: r.font ?? undefined, ...(r.type !== "table" ? { size: r.size ?? undefined, color: r.color ?? undefined } : {}), bold: r.bold == null ? undefined : !!r.bold, italic: r.italic == null ? undefined : !!r.italic, align: (r.align ?? undefined) as TextStyle["align"], valign: (r.valign ?? undefined) as TextStyle["valign"] });
    delete options.style;
    const e = clean({
      ...options,
      type: r.type,
      x: r.x,
      y: r.y,
      w: r.w,
      h: r.h,
      slot: r.slot ?? undefined,
      text: r.text ?? undefined,
      src: r.src ?? undefined,
      fill: r.fill ?? undefined,
      shape: r.shape ?? undefined,
      when: r.show_when ?? undefined,
      not: r.show_unless ?? undefined,
      ...(r.type === "table" ? { size: r.size ?? undefined, color: r.color ?? undefined } : Object.keys(style).length ? { style } : {}),
    }) as Record<string, any>;
    if (r.type === "items") e.item = sorted.filter((c) => c.parent_id === r.id).map(build);
    if (r.type === "table") e.cols ??= [];
    return e as Element;
  };
  return sorted.filter((r) => r.parent_id === null).map(build);
}

export const templateOfRows = (l: LayoutRow, rows: ElementRow[]): Template => clean({ id: l.key, name: l.name, description: l.description ?? undefined, look: l.look ?? undefined, example: l.example ?? undefined, background: l.background ?? undefined, favorite: !!l.favorite, builtin: !!l.builtin, elements: elementsOf(rows) });
