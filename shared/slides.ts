/**
 * Presentations: the look and the content apart.
 * - A layout (the look, one JSON file) is a slide's elements placed in inches on a 13.333 × 7.5 in slide: texts,
 *   shapes, pictures, a report view (Power BI or pictures, with numbered marks), a table, and repeated items (cards,
 *   agenda lines, legend lines). Elements are bound to slots the content fills (title, subtitle, body, image,
 *   powerbi, items…), or fixed (a logo, a band, a label).
 * - The content is markdown, one slide per `---` block: a `template:` line (and other `key: value` lines), then
 *   `# Title`, `## Subtitle`, text and bullets (the body), `![](…)` pictures, Power BI links (a report page, or a
 *   visual: …/reports/<id>/<page>/<visual>), a markdown table, and the repeated items: bullets (`**Value** label`)
 *   or sections `### Heading` (with `@field: value` lines, then the section's text).
 * The same resolved elements are drawn as HTML (the app, the AI's pictures, the PDF) and as PowerPoint shapes.
 */
export const SLIDE = { w: 13.333, h: 7.5, dpi: 96 };
export const GOLD = "#A57C37";
export const GREEN = "#00B050";
/** The colors of numbered marks (an item's `@tone:`), or any #hex. */
const TONES: Record<string, string> = { green: GREEN, red: "#E3000F", pink: "#B5476B", blue: "#0070C0" };
export const toneOf = (t?: string) => TONES[(t ?? "").toLowerCase()] ?? (/^#[0-9a-f]{6}$/i.test(t ?? "") ? t! : GOLD);

export type TextStyle = { font?: string; size?: number; color?: string; bold?: boolean; italic?: boolean; underline?: boolean; align?: "left" | "center" | "right"; valign?: "top" | "middle" | "bottom"; upper?: boolean; spacing?: number; lineHeight?: number; bullets?: boolean; /** A text is made smaller to fit its box unless `false`. */ fit?: boolean; /** The size a short text may grow to (pt), while it fits. */ max?: number; hug?: boolean; rotate?: number };
export type Box = { x: number; y: number; w: number; h: number };
export type Line = { color?: string; width?: number; dash?: boolean };
type Cond = { when?: string; not?: string };
export type Element = Cond &
  (
    | (Box & { type: "text"; slot?: string; text?: string; style?: TextStyle; fill?: string; href?: string; grow?: boolean })
    | (Box & { type: "shape"; shape?: "rect" | "roundRect" | "ellipse" | "line"; fill?: string; line?: Line; radius?: number; shadow?: boolean })
    | (Box & { type: "image"; slot?: string; src?: string; fit?: "cover" | "contain"; round?: boolean })
    | (Box & { type: "powerbi"; slot?: string })
    | (Box & { type: "view"; /** The smallest a part of a report may be drawn (0.6 = 60 % of its size): below, it is an error. */ minScale?: number })
    | (Box & { type: "table"; cols: number[]; headH?: number; rowH?: number; minRows?: number; headFill?: string; headColor?: string; fills?: string[]; size?: number; color?: string; boldFirst?: boolean })
    | (Box & { type: "items"; slot?: string; direction?: "row" | "column" | "grid" | "stack"; inches?: boolean; columns?: number; gap?: number; max?: number; minH?: number; /** stack: how much bigger the texts get when the box has room (1.3 = up to 30 %). */ grow?: number; /** stack: the room left makes the cells taller. */ stretch?: boolean; /** stack: the gap the room left may open (inches). */ spread?: number; valign?: "top" | "middle"; /** grid: rows filled evenly (5 items, 4 columns: 3 + 2), fewer items than columns: wider cells. */ balance?: boolean; cw?: number; ch?: number; filter?: string; item: Element[] })
  );
export type Template = { id: string; name: string; description?: string; /** What the slide looks like (shapes, places, colors), for an agent that cannot see it. */ look?: string; example?: string; favorite?: boolean; builtin?: boolean; background?: string; elements: Element[] };

export type Item = { value?: string; label?: string; text: string; index: string; num?: string; title?: string; body?: string; fields: Record<string, string> };
/** `views`: Power BI views placed freely on the slide (`@view x,y,w,h <link>` lines: each its own page, visual and filters). */
export type SlideContent = { template: string; fields: Record<string, string>; title?: string; subtitle?: string; body?: string; images: string[]; powerbi: string[]; views: { box: Box; url: string }[]; items: Item[]; table?: string[][]; notes?: string; source: string };
/** What is known of a picture or a report page: its size; for a visual's link, its place on the page (fractions). */
export type Zone = { page: { w: number; h: number }; box?: Box };
export type Zones = Record<string, Zone>;

/* ---------------------------------- Content ---------------------------------- */

const FIELD = /^([A-Za-z][\w-]*)\s*:\s*(.*)$/;
const PBI = /https:\/\/app\.powerbi\.com\/\S+/;
const NO_NUMBER = /^(warning|note|info)$/i;

/** The slides' markdown blocks (split on `---` lines; a block of `key: value` lines belongs to the next one). */
export function slideBlocks(markdown: string): string[] {
  const parts = markdown.replace(/\r/g, "").split(/^---[ \t]*$/m);
  const out: string[] = [];
  let pending = "";
  for (const p of parts) {
    const lines = p.split("\n").filter((l) => l.trim());
    if (!lines.length) continue;
    if (lines.every((l) => FIELD.test(l.trim()) && !/^https?:/.test(l.trim()))) pending += `${p.trim()}\n`;
    else (out.push(`${pending}${p.trim()}`.trim()), (pending = ""));
  }
  if (pending) out.push(pending.trim());
  return out;
}

/** The deck's markdown from its blocks (each block's fields as its front matter). */
export function joinBlocks(blocks: string[]) {
  return blocks
    .map((b) => {
      const lines = b.split("\n");
      const head: string[] = [];
      while (lines.length && FIELD.test(lines[0].trim()) && !/^https?:/.test(lines[0].trim()) && !lines[0].startsWith("#")) head.push(lines.shift()!);
      return `---\n${head.join("\n")}${head.length ? "\n---\n" : ""}${lines.join("\n").trim()}`;
    })
    .join("\n\n");
}

/** A picture's source: a bare file name is one of the layouts' pictures. */
export const normSrc = (s: string) => (/^(https?:|asset:|file:|layout:|project:|data:)/.test(s) ? s : `layout:${s}`);

/** A visual's link from its page's link and its name (or the link itself). */
export const visualUrl = (page: string, v: string) => (/^https?:/.test(v) ? v : `${page.replace(/[?#].*$/, "").replace(/\/+$/, "")}/${v}`);
/** The visuals of a legend line (names or links, separated by commas or spaces). */
export const visualList = (v?: string) => (v ?? "").split(/[\s,]+/).filter(Boolean);
/** The smallest box holding all the boxes. */
const union = (b: Box[]): Box | undefined => {
  if (!b.length) return undefined;
  const x0 = Math.min(...b.map((r) => r.x)), y0 = Math.min(...b.map((r) => r.y));
  return { x: x0, y: y0, w: Math.max(...b.map((r) => r.x + r.w)) - x0, h: Math.max(...b.map((r) => r.y + r.h)) - y0 };
};
/** A box kept within the page (fractions). */
const clampBox = (b: Box): Box => {
  const x = Math.max(0, Math.min(1, b.x)), y = Math.max(0, Math.min(1, b.y));
  return { x, y, w: Math.max(0.01, Math.min(1 - x, b.w)), h: Math.max(0.01, Math.min(1 - y, b.h)) };
};
/** The largest box with the proportions of a part of a page (`region`, fractions; the whole page by default), centered in `box`. */
export function fitIn(box: Box, page: { w: number; h: number }, region: Box = { x: 0, y: 0, w: 1, h: 1 }): Box {
  const aspect = (region.w * page.w) / (region.h * page.h);
  const s = Math.min(box.w / aspect, box.h);
  return { x: box.x + (box.w - s * aspect) / 2, y: box.y + (box.h - s) / 2, w: s * aspect, h: s };
}
/** A link of one visual (…/reports/<id>/<page>/<visual>), not of a page. */
export const isVisualLink = (u: string) => /reports\/[0-9a-f-]{36}\/[^/?#]+\/[^/?#]+/i.test(u);
/** A link without its visual: the link of its page (one picture, one live report page for all its slides). */
export const pageLink = (u: string) => u.replace(/(reports\/[0-9a-f-]{36}\/[^/?#]+)\/[^/?#]+/i, "$1");

/** One slide's content: its fields, title, subtitle, body, pictures, Power BI links, table, items, notes. */
export function slideContent(block: string): SlideContent {
  const lines = block.split("\n");
  const fields: Record<string, string> = {};
  while (lines.length && (FIELD.test(lines[0].trim()) || !lines[0].trim()) && !/^https?:/.test(lines[0].trim()) && !lines[0].startsWith("#")) {
    const m = lines.shift()!.trim().match(FIELD);
    if (m) fields[m[1].toLowerCase()] = m[2].trim();
  }
  let text = lines.join("\n");
  let notes: string | undefined;
  text = text.replace(/<!--\s*notes?:?([\s\S]*?)-->/i, (_, n) => ((notes = n.trim()), ""));
  const images: string[] = [];
  const powerbi: string[] = [];
  const views: SlideContent["views"] = [];
  text = text.replace(/^@view\s+([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s+(\S+)\s*$/gm, (_, x, y, w, h, url) => (views.push({ box: { x: Number(x), y: Number(y), w: Number(w), h: Number(h) }, url }), ""));
  text = text.replace(/!\[[^\]]*\]\(([^)\s]+)[^)]*\)/g, (_, src) => (images.push(src), ""));
  // A link alone on its line is a view; inside a sentence or a field (`@link:`) it stays a link.
  text = text.replace(/^\s*\[[^\]]*\]\((https:\/\/app\.powerbi\.com[^)\s]+)\)\s*$/gm, (_, u) => (powerbi.push(u), ""));
  text = text.replace(new RegExp(`^\\s*(${PBI.source})\\s*$`, "gm"), (_, u) => (powerbi.push(u), ""));
  let title: string | undefined;
  let subtitle: string | undefined;
  text = text.replace(/^#\s+(.+)$/m, (_, t) => ((title = t.trim()), ""));
  text = text.replace(/^##\s+(.+)$/m, (_, t) => ((subtitle = t.trim()), ""));
  // A markdown table (before the sections): its rows, the first one the header.
  let table: string[][] | undefined;
  text = text.replace(/(?:^\|.*\|[ \t]*\n?)+/m, (t) => {
    table = t
      .split("\n")
      .filter((l) => l.trim() && !/^\|[\s:|-]+\|?\s*$/.test(l))
      .map((l) => l.trim().replace(/^\||\|$/g, "").split("|").map((c) => c.trim().replace(/<br\s*\/?>/gi, "\n")));
    return "";
  });
  const items: Item[] = [];
  const sections = text.split(/^###[ \t]+/m);
  let counted = 0;
  const add = (it: Omit<Item, "index" | "num">) => {
    const numbered = !NO_NUMBER.test(it.fields.kind ?? "");
    items.push({ ...it, index: String(items.length + 1).padStart(2, "0"), ...(numbered ? { num: String(++counted) } : {}) });
  };
  if (sections.length > 1) {
    // Sections: `### Heading`, `@field: value` lines, then the section's text.
    for (const s of sections.slice(1)) {
      const [head, ...rest] = s.split("\n");
      const f: Record<string, string> = {};
      const body = rest
        .filter((l) => {
          const m = l.match(/^@([\w-]+)\s*:?\s*(.*)$/);
          if (m) f[m[1].toLowerCase()] = m[2].trim();
          return !m;
        })
        .join("\n")
        .replace(/\n{3,}/g, "\n\n")
        .trim();
      add({ title: head.trim(), body: body || undefined, text: [head.trim(), body].filter(Boolean).join("\n"), fields: f });
    }
    text = sections[0];
  } else {
    // List items: for repeated elements ("**1,97 Md$** Revenue", "Agenda line").
    for (const m of text.matchAll(/^(?:[-*+]|\d+[.)])\s+(.+)$/gm)) {
      const line = m[1].trim();
      const b = line.match(/^\*\*(.+?)\*\*\s*[:—–-]?\s*(.*)$/);
      add({ value: b?.[1], label: b ? b[2] : undefined, text: line, fields: {} });
    }
  }
  const body = text.replace(/\n{3,}/g, "\n\n").trim();
  return { template: fields.template ?? fields.layout ?? "content", fields, title: fields.title ?? title, subtitle: fields.subtitle ?? subtitle, body: body || undefined, images: [...(fields.image ? [fields.image] : []), ...images], powerbi: [...(fields.powerbi ? [fields.powerbi] : []), ...powerbi], views, items, table, notes: fields.notes ?? notes, source: block };
}

/** The slides of a deck; each knows its number (slot `number`). */
export const parseSlides = (markdown: string) =>
  slideBlocks(markdown).map((b, i) => {
    const c = slideContent(b);
    return { ...c, fields: { number: String(i + 1), ...c.fields } };
  });

/** The part of the report page a slide shows (`crop:` or `zone:`): x,y,w,h in page pixels, or the visuals it holds. */
const cropOf = (c: SlideContent) => c.fields.crop ?? c.fields.zone;
const isPlace = (s?: string) => /^\s*-?[\d.]+(\s*[,\s]\s*-?[\d.]+){3}\s*$/.test(s ?? "");
const cropVisuals = (c: SlideContent) => (isPlace(cropOf(c)) ? [] : visualList(cropOf(c)));

/** The links and pictures of a slide whose size or place is needed to draw it (its report page, its visuals, its pictures). */
export function zoneKeys(c: SlideContent): string[] {
  const page = c.powerbi[0];
  const keys: string[] = [...c.powerbi, ...c.views.map((v) => v.url)];
  if (page) for (const v of [...c.items.flatMap((it) => visualList(it.fields.visual)), ...cropVisuals(c)]) keys.push(visualUrl(pageLink(page), v));
  for (const i of c.images) keys.push(normSrc(i));
  return [...new Set(keys)];
}

/* ------------------------------ Text measure ------------------------------ */

const plain = (s: string) => s.replace(/\*\*(.+?)\*\*/g, "$1").replace(/(^|[^*])\*([^*]+)\*/g, "$1$2").replace(/`([^`]+)`/g, "$1").replace(/\[([^\]]+)\]\([^)]+\)/g, "$1");

/** A text's width in em: the letters of a wide sans-serif (Century Gothic, the widest of the slides' fonts), by kind. */
function textWidth(s: string) {
  let w = 0;
  for (const ch of s) w += /[ .,;:'’!|ijl]/.test(ch) ? 0.28 : /[frtI()[\]\-/"“”•]/.test(ch) ? 0.37 : /[mwMW%@—…]/.test(ch) ? 0.9 : /[A-ZÀ-Þ&]/.test(ch) ? 0.71 : 0.57;
  return w;
}

/** The lines a paragraph takes in a width in em, broken between words as the slides do. */
function lineCount(p: string, width: number) {
  let lines = 1, at = 0;
  for (const word of p.split(/(?<=\s)/)) {
    const w = textWidth(word), bare = textWidth(word.trimEnd());
    if (at && at + bare > width) (lines++, (at = 0));
    if (bare > width) lines += Math.floor(bare / width);
    at += bare > width ? bare % width : w;
  }
  return lines;
}

/** The height in inches of a text in a box of this width (an estimate, on the tall side). */
export function textHeight(text: string, size: number, w: number, o: { bold?: boolean; lineHeight?: number; rich?: boolean } = {}) {
  const em = size / 72;
  const paras = text.split("\n").filter((l) => l.trim());
  let lines = 0;
  for (const p of paras) {
    const m = o.rich ? p.match(/^(\s*)(?:[-*+]|\d+[.)])\s+(.*)$/) : null;
    const indent = m ? em * 1.1 * (1 + Math.min(2, Math.floor(m[1].length / 2))) : 0;
    const bold = o.bold || /^\s*(?:[-*+]\s+)?\*\*[^*]+\*\*\s*$/.test(p);
    lines += lineCount(plain(m ? m[2] : p.trim()), Math.max(0.2, w - indent) / (em * (bold ? 1.09 : 1.02)));
  }
  return lines * em * (o.lineHeight ?? 1.2) + (o.rich ? paras.length * em * 0.35 : 0);
}

/** The font size (pt) at which a text fits its box: from `max` (the given size by default) down to 55 % of the given one. */
export function fitSize(text: string, size: number, w: number, h: number, o: { bold?: boolean; lineHeight?: number; rich?: boolean; max?: number } = {}) {
  let s = Math.max(size, o.max ?? size);
  const over = () => {
    const tall = textHeight(text, s, w, o);
    // One line in a box drawn just around it is as it was meant.
    return tall > h * 1.03 && !(s <= size && tall <= (s / 72) * (o.lineHeight ?? 1.2) * 1.01);
  };
  while (s > size * 0.55 && over()) s -= size * 0.03;
  return Math.round(s * 10) / 10;
}

/* ------------------------------ Template × content ------------------------------ */

/** A concrete element of a slide: what is drawn (its text as inline markdown, its picture, its Power BI link). */
export type Drawn =
  | (Box & { type: "text"; text: string; style: TextStyle; fill?: string; rich: boolean; href?: string; over?: boolean })
  | (Box & { type: "shape"; shape: string; fill?: string; line?: Line; radius?: number; shadow?: boolean; over?: boolean })
  | (Box & { type: "image"; src: string; fit: "cover" | "contain"; round?: boolean })
  | (Box & { type: "powerbi"; url: string; region?: Box; page?: { w: number; h: number } });

/** The value of a slot from the content (`image2`: the second picture, `items`: the list). */
function slotValue(c: SlideContent, slot: string): string | undefined {
  const n = Number(slot.match(/(\d+)$/)?.[1] ?? 1) - 1;
  const base = slot.replace(/\d+$/, "");
  if (base === "image") return c.images[n];
  if (base === "powerbi") return c.powerbi[n];
  if (slot === "title") return c.title;
  if (slot === "subtitle") return c.subtitle;
  if (slot === "body") return c.body;
  if (slot === "notes") return c.notes;
  return c.fields[slot.toLowerCase()];
}

const itemValue = (it: Item, slot: string): string | undefined => {
  // The title in bold over the text: one text for a legend line.
  if (slot === "rich") return it.title ? `**${it.title}**${it.body ? `\n${it.body}` : ""}` : it.body;
  const v = (it as unknown as Record<string, unknown>)[slot];
  return typeof v === "string" ? v : it.fields[slot.toLowerCase()];
};

const nums = (s: string | undefined) => (s ?? "").split(/[,\s]+/).map(Number).filter((n) => Number.isFinite(n));
const rect = (a: number[]): Box | undefined => (a.length === 4 ? { x: a[0], y: a[1], w: a[2], h: a[3] } : undefined);

/** Frames of neighbours a little apart (4 px): two visuals that touch, or overlap by a hair, keep each its own four sides. */
function apart(frames: Box[]): Box[] {
  const gap = 4 / SLIDE.dpi, hair = 0.15;
  const out = frames.map((f) => ({ ...f }));
  const push = (a: Box, b: Box, at: "x" | "y", size: "w" | "h") => {
    const between = b[at] - (a[at] + a[size]);
    if (between >= gap || between < -hair) return;
    const d = (gap - between) / 2;
    a[size] -= d;
    b[at] += d;
    b[size] -= d;
  };
  for (const a of out)
    for (const b of out) {
      if (a === b) continue;
      const overlap = (at: "x" | "y", size: "w" | "h") => Math.min(a[at] + a[size], b[at] + b[size]) - Math.max(a[at], b[at]);
      if (a.x < b.x && a.x + a.w < b.x + b.w && overlap("y", "h") > hair) push(a, b, "x", "w");
      if (a.y < b.y && a.y + a.h < b.y + b.h && overlap("x", "w") > hair) push(a, b, "y", "h");
    }
  return out;
}

/** The elements of a slide: the template's, bound to the content (empty slots left out, items repeated, marks on the view). */
export function resolveSlide(t: Template, c: SlideContent, zones: Zones = {}): Drawn[] {
  const out: Drawn[] = [];
  // With repeated bullets on the template, the list lines are the items, not the body (sections leave the body alone).
  const sectioned = c.items.some((i) => i.title !== undefined);
  const listed = !sectioned && t.elements.some((e) => e.type === "items");
  const body = listed ? c.body?.replace(/^(?:[-*+]|\d+[.)])\s+.+$/gm, "").replace(/\n{3,}/g, "\n\n").trim() : c.body;
  const lookup = (key: string, item?: Item) => (item ? itemValue(item, key) : slotValue(c, key));
  const shown = (e: Element, item?: Item) => {
    const test = (expr: string) => {
      const [k, v] = expr.split("=");
      const val = lookup(k.trim(), item) ?? "";
      return v === undefined ? !!val.trim() : val.trim().toLowerCase() === v.trim().toLowerCase();
    };
    return (!e.when || test(e.when)) && (!e.not || !test(e.not));
  };
  const text = (box: Box, value: string, e: Extract<Element, { type: "text" }>, k: number, rich: boolean, over?: boolean) => {
    const style = { ...(e.style ?? {}) };
    if (style.size) style.size *= k;
    if (style.fit !== false && style.size && !style.rotate) style.size = fitSize(value, style.size, box.w, box.h, { bold: style.bold, lineHeight: style.lineHeight, rich, max: style.max && style.max * k });
    // A text on its own band: the band is as wide as the text.
    if (style.hug) box = { ...box, w: Math.min(box.w, plain(value).length * ((style.size ?? 12) / 72) * (style.bold ? 0.6 : 0.55) + 0.3) };
    out.push({ ...box, type: "text", text: value, style, fill: e.fill, rich, over });
  };

  const add = (e: Element, item?: Item, dx = 0, dy = 0, k = 1) => {
    if (!shown(e, item)) return;
    const box = { x: e.x + dx, y: e.y + dy, w: e.w, h: e.h };
    if (e.type === "shape") return void out.push({ ...box, type: "shape", shape: e.shape ?? "rect", fill: e.fill, line: e.line, radius: e.radius, shadow: e.shadow });
    if (e.type === "text") {
      const given = e.slot ? (item ? itemValue(item, e.slot) : e.slot === "body" ? body : slotValue(c, e.slot)) : undefined;
      // A link's field: an address, or `[label](address)` (the label then replaces the layout's own text).
      const target = e.href ? (item ? itemValue(item, e.href) : slotValue(c, e.href)) : undefined;
      const labelled = target?.trim().match(/^\[([^\]]+)\]\(([^)\s]+)\)$/);
      const href = labelled?.[2] ?? target;
      const value = given?.trim() ? given : (labelled?.[1] ?? e.text);
      if (!value?.trim()) return;
      text(box, value, e, k, e.slot === "body" || e.slot === "text" || e.slot === "rich", undefined);
      if (href) (out[out.length - 1] as Extract<Drawn, { type: "text" }>).href = href;
      return;
    }
    if (e.type === "image") {
      const src = (e.slot ? (item ? itemValue(item, e.slot) : slotValue(c, e.slot)) : undefined) || e.src;
      if (src) out.push({ ...box, type: "image", src: normSrc(src), fit: e.fit ?? "cover", round: e.round });
      return;
    }
    if (e.type === "powerbi") {
      const url = slotValue(c, e.slot ?? "powerbi");
      const z = url ? zones[url] : undefined;
      // A visual placed by the report's structure: cut from its page (the page's one picture, its one live view).
      if (url && isVisualLink(url) && z?.box) out.push({ ...fitIn(box, z.page, z.box), type: "powerbi", url: pageLink(url), region: z.box, page: z.page });
      else if (url) out.push({ ...box, type: "powerbi", url, ...(z && !isVisualLink(url) ? { page: z.page } : {}) });
      return;
    }
    if (e.type === "view") return view(box);
    if (e.type === "table") return table(e, box);
    if (e.type === "items") {
      const list = c.items
        .map((it, i) => ({ ...it, fields: { ...it.fields, current: String(i + 1) === (c.fields.current ?? "") ? "1" : "", odd: i % 2 === 0 ? "1" : "" } as Record<string, string> }))
        .filter((it) => (e.filter ? (e.filter.startsWith("!") ? !it.fields[e.filter.slice(1).toLowerCase()] : e.filter.includes("=") ? it.fields[e.filter.split("=")[0]] === e.filter.split("=")[1] : !!it.fields[e.filter]) : true))
        .slice(0, e.max ?? 12);
      if (!list.length) return;
      const gap = e.gap ?? 0.2;
      const dir = e.direction ?? "column";
      const place = (inner: Element, cw: number, ch: number): Element =>
        e.inches || dir === "stack"
          ? ({ ...inner, w: inner.w <= 0 ? cw - inner.x + inner.w : inner.w, h: inner.h <= 0 ? ch - inner.y + inner.h : inner.h } as Element)
          : ({ ...inner, x: inner.x * cw, y: inner.y * ch, w: inner.w * cw, h: inner.h * ch } as Element);
      if (dir === "stack") {
        // Cells as tall as their text needs; a list too long for its box is drawn smaller as a whole (texts, numbers, paddings).
        const small = (inner: Element, k: number): Element => (k >= 1 ? inner : ({ ...inner, x: inner.x < e.w / 2 ? inner.x * k : inner.x, y: inner.y * k, ...(inner.w > 0 && { w: inner.w * k }), ...(inner.h > 0 && { h: inner.h * k }) } as Element));
        const heights = (k: number) =>
          list.map((it) => {
            let h = (e.minH ?? 0.4) * Math.min(1, k);
            for (const one of e.item) {
              if (!shown(one, it)) continue;
              const el = small(one, k);
              const w = el.w <= 0 ? e.w - el.x + el.w : el.w;
              if (el.type === "text" && (el.grow || el.h <= 0)) {
                const v = el.slot ? itemValue(it, el.slot) : el.text;
                if (v?.trim()) h = Math.max(h, el.y + textHeight(v, (el.style?.size ?? 12) * k, w, { bold: el.style?.bold, lineHeight: el.style?.lineHeight, rich: el.slot === "body" || el.slot === "text" || el.slot === "rich" }) + 0.08 * Math.min(1, k));
              } else if (el.h > 0) h = Math.max(h, el.y + el.h);
            }
            return h;
          });
        let k = Math.max(1, e.grow ?? 1);
        let hs = heights(k);
        const gapOf = () => gap * Math.min(1, k);
        const total = () => hs.reduce((a, b) => a + b, 0) + gapOf() * (list.length - 1);
        while (total() > e.h && k > 0.5) hs = heights((k -= 0.02));
        const squeeze = total() > e.h ? (e.h - gapOf() * (list.length - 1)) / hs.reduce((a, b) => a + b, 0) : 1;
        // The room left: taller cells, then wider gaps, then the list in the middle of its box.
        const room = Math.max(0, e.h - total());
        const taller = e.stretch ? room / list.length : 0;
        const open = !e.stretch && e.spread && list.length > 1 ? Math.min(gapOf() + room / (list.length - 1), Math.max(gapOf(), e.spread)) : gapOf();
        const left = e.stretch ? 0 : Math.max(0, room - (open - gapOf()) * (list.length - 1));
        let y = e.y + dy + (e.valign === "middle" ? left / 2 : 0);
        list.forEach((it, i) => {
          const ch = hs[i] * squeeze + taller;
          for (const inner of e.item) add(place(small(inner, k), e.w, ch), it, e.x + dx, y, k);
          y += ch + open;
        });
        return;
      }
      const most = Math.max(1, e.columns ?? 3);
      const cols = dir === "row" ? list.length : dir === "grid" ? (e.balance ? Math.ceil(list.length / Math.ceil(list.length / most)) : most) : 1;
      const rows = Math.ceil(list.length / cols);
      const cw = e.cw ? Math.min(e.cw, (e.w - gap * (cols - 1)) / cols) : (e.w - gap * (cols - 1)) / cols;
      const ch = e.ch ?? (dir === "row" ? e.h : (e.h - gap * (rows - 1)) / rows);
      const left = e.cw ? (e.w - (cw * Math.min(cols, list.length) + gap * (Math.min(cols, list.length) - 1))) / 2 : 0;
      // The same text of every cell at one size: the one at which the longest fits.
      const cells = e.item.map((inner) => {
        const p = place(inner, cw, ch);
        if (p.type !== "text" || !p.style?.size || p.style.fit === false || p.style.rotate) return p;
        const { size, bold, lineHeight, max } = p.style;
        const rich = p.slot === "body" || p.slot === "text" || p.slot === "rich";
        const sizes = list.filter((it) => shown(p, it)).flatMap((it) => {
          const v = p.slot ? itemValue(it, p.slot) : p.text;
          return v?.trim() ? [fitSize(v, size, p.w, p.h, { bold, lineHeight, rich, max })] : [];
        });
        return sizes.length ? { ...p, style: { ...p.style, size: Math.min(...sizes), max: undefined } } : p;
      });
      list.forEach((it, i) => {
        const cx = e.x + dx + left + (i % cols) * (cw + gap);
        const cy = e.y + dy + Math.floor(i / cols) * (ch + gap);
        for (const cell of cells) add(cell, it, cx, cy, k);
      });
    }
  };

  /** A numbered mark: a frame around what the legend describes, its number on a corner no other number holds. */
  const taken: Box[] = [];
  const mark = (r: Box, num: string, tone: string, corner: "left" | "right" = "left") => {
    out.push({ ...r, type: "shape", shape: "rect", line: { color: tone, width: 2 }, over: true });
    const d = 0.33;
    const at = (side: "left" | "right", bottom = false): Box => ({ x: Math.min(SLIDE.w - d - 0.02, Math.max(0.02, side === "left" ? r.x - d * 0.55 : r.x + r.w - d * 0.45)), y: Math.min(SLIDE.h - d - 0.02, Math.max(0.02, (bottom ? r.y + r.h : r.y) - d * 0.55)), w: d, h: d });
    const other = corner === "left" ? "right" : "left";
    const free = (b: Box) => !taken.some((t) => Math.abs(t.x - b.x) < d && Math.abs(t.y - b.y) < d);
    const box = [at(corner), at(other), at(corner, true), at(other, true)].find(free) ?? at(corner);
    taken.push(box);
    out.push({ ...box, type: "shape", shape: "ellipse", fill: tone, shadow: true, over: true });
    text(box, num, { type: "text", x: 0, y: 0, w: 0, h: 0, style: { size: 13, color: "#FFFFFF", align: "center", valign: "middle", fit: false } }, 1, false, true);
  };

  /** A markdown table as cells: a header row, then the rows (empty ones added up to `minRows`). */
  const table = (e: Extract<Element, { type: "table" }>, box: Box) => {
    const rows = c.table;
    if (!rows?.length) return;
    const size = e.size ?? 12;
    const count = Math.max(...rows.map((r) => r.length));
    // More or fewer columns than the layout plans: the first keeps its share (at most 35 %), the others share the rest.
    const widths = count === e.cols.length ? e.cols.map((f) => f * box.w) : count < 2 ? [box.w] : [Math.min(e.cols[0] ?? 0.35, 0.35) * box.w, ...Array(count - 1).fill((1 - Math.min(e.cols[0] ?? 0.35, 0.35)) * box.w / (count - 1))];
    const head = rows[0];
    const body = [...rows.slice(1)];
    while (body.length < (e.minRows ?? 0)) body.push(head.map(() => ""));
    let y = box.y;
    const headH = e.headH ?? 0.5;
    const row = (cells: string[], h: number, fill: string | undefined, style: TextStyle) => {
      let x = box.x;
      cells.forEach((cell, i) => {
        const w = widths[i] ?? 1;
        out.push({ x, y, w: w - 0.03, h: h - 0.03, type: "shape", shape: "rect", fill });
        if (cell.trim()) out.push({ x: x + 0.1, y, w: w - 0.2, h: h - 0.03, type: "text", text: cell, rich: false, style: { ...style, bold: style.bold || (e.boldFirst && i === 0 && style !== headStyle) } });
        x += w;
      });
      y += h;
    };
    const headStyle: TextStyle = { size, color: e.headColor ?? "#FFFFFF", bold: true, valign: "middle" };
    row(head, headH, e.headFill ?? GOLD, headStyle);
    body.forEach((cells, n) => {
      const need = Math.max(...cells.map((cell, i) => (cell.trim() ? textHeight(cell, size, (widths[i] ?? 1) - 0.2, {}) + 0.2 : 0)));
      row(cells, Math.max(e.rowH ?? 0.45, need), (e.fills ?? ["#E0D5CA", "#EFEAE5"])[n % (e.fills?.length ?? 2)], { size, color: e.color ?? "#000000", valign: "middle" });
    });
  };

  /** The report view: a Power BI page (cropped to its marks or to `crop`) or pictures, with the numbered marks of the legend. */
  const view = (box: Box) => {
    const marks: { num: string; tone: string; zone?: Box; on: number; frame: boolean }[] = c.items.flatMap((it) => (it.num && (it.fields.visual || it.fields.zone || it.fields.frame) ? [{ num: it.num, tone: toneOf(it.fields.tone), zone: it.fields.visual && c.powerbi[0] ? union(visualList(it.fields.visual).map((v) => zones[visualUrl(pageLink(c.powerbi[0]), v)]?.box).filter(Boolean) as Box[]) : rect(nums(it.fields.zone)), on: Number(it.fields.on ?? 1) - 1, frame: !!it.fields.frame }] : []));
    const page = c.powerbi[0];
    if (page) {
      // A visual's link: its zone of the page (once the report's structure places it), cut from the page.
      const visual = isVisualLink(page) ? zones[page]?.box : undefined;
      if (isVisualLink(page) && !visual) return void out.push({ ...box, type: "powerbi", url: page });
      const known = zones[page]?.page;
      const size = known ?? { w: 1280, h: 720 };
      const px = (b: Box): Box => ({ x: b.x / size.w, y: b.y / size.h, w: b.w / size.w, h: b.h / size.h });
      // A frame placed by hand is in page pixels, as the report's visuals are (or in fractions of the page).
      for (const m of marks) if (m.zone && [m.zone.x, m.zone.y, m.zone.w, m.zone.h].some((v) => v > 1)) m.zone = known && px(m.zone);
      const boxes = marks.map((m) => m.zone).filter(Boolean) as Box[];
      const crop = isPlace(cropOf(c)) ? rect(nums(cropOf(c))) : undefined;
      const named = cropVisuals(c).map((v) => zones[visualUrl(pageLink(page), v)]?.box).filter(Boolean) as Box[];
      let region: Box = { x: 0, y: 0, w: 1, h: 1 };
      // A crop in page pixels needs the page's size: until it is known, the whole page.
      if (crop && known) region = clampBox(px(crop));
      else if (named.length || boxes.length || visual) {
        const all = named.length ? [...named, ...boxes] : boxes.length ? boxes : [visual!];
        const x0 = Math.min(...all.map((b) => b.x)), y0 = Math.min(...all.map((b) => b.y));
        const x1 = Math.max(...all.map((b) => b.x + b.w)), y1 = Math.max(...all.map((b) => b.y + b.h));
        const padX = (boxes.length ? 14 : 8) / size.w, padY = (boxes.length ? 14 : 8) / size.h;
        region = { x: Math.max(0, x0 - padX), y: Math.max(0, y0 - padY), w: 0, h: 0 };
        region.w = Math.min(1, x1 + padX) - region.x;
        region.h = Math.min(1, y1 + padY) - region.y;
        // A strip too thin to read: the view is made taller.
        const minH = region.w * size.w / 2.4 / size.h;
        if (boxes.length && region.h < minH) region = { ...region, y: Math.max(0, Math.min(1 - minH, region.y - (minH - region.h) / 2)), h: Math.min(1, minH) };
      }
      const r = fitIn(box, size, region);
      out.push({ ...r, type: "powerbi", url: pageLink(page), ...(known ? { page: known } : {}), ...(region.w < 1 || region.h < 1 ? { region } : {}) });
      const framed = marks.filter((m) => m.zone);
      const frames = apart(framed.map(({ zone: z }) => ({ x: r.x + ((z!.x - region.x) / region.w) * r.w, y: r.y + ((z!.y - region.y) / region.h) * r.h, w: (z!.w / region.w) * r.w, h: (z!.h / region.h) * r.h })));
      framed.forEach((m, i) => mark(frames[i], m.num, m.tone));
      return;
    }
    const srcs = c.images.slice(0, 4).map(normSrc);
    if (!srcs.length) return;
    // Pictures side by side, as tall as the box allows.
    const gap = 0.3;
    const ar = srcs.map((s) => (zones[s]?.page ? zones[s].page.w / zones[s].page.h : 0.6));
    const h = Math.min(box.h, (box.w - gap * (srcs.length - 1)) / ar.reduce((a, b) => a + b, 0));
    const width = ar.reduce((a, b) => a + b * h, 0) + gap * (srcs.length - 1);
    let x = box.x + (box.w - width) / 2;
    const y = box.y + (box.h - h) / 2;
    const placed = srcs.map((src, i) => {
      const r = { x, y, w: ar[i] * h, h };
      out.push({ ...r, type: "image", src, fit: "contain" });
      x += r.w + gap;
      return r;
    });
    const all = { x: placed[0].x, y, w: width, h };
    for (const m of marks) {
      if (m.frame) mark({ x: all.x - 0.08, y: all.y - 0.08, w: all.w + 0.16, h: all.h + 0.16 }, m.num, m.tone, "right");
      else if (m.zone && placed[m.on]) mark({ x: placed[m.on].x + m.zone.x * placed[m.on].w, y: y + m.zone.y * h, w: m.zone.w * placed[m.on].w, h: m.zone.h * h }, m.num, m.tone);
    }
  };

  for (const e of t.elements) add(e);
  // Views placed freely, above the layout: a visual cut from its page, a page fitted in its box.
  for (const v of c.views) {
    const z = zones[v.url];
    if (isVisualLink(v.url) && z?.box) out.push({ ...fitIn(v.box, z.page, z.box), type: "powerbi", url: pageLink(v.url), region: z.box, page: z.page });
    else out.push({ ...(z && !isVisualLink(v.url) ? fitIn(v.box, z.page) : v.box), type: "powerbi", url: v.url, ...(z && !isVisualLink(v.url) ? { page: z.page } : {}) });
  }
  // A legend beside views placed freely: its marks around the visuals it names, or a place of the slide (`@box:`).
  if (!(c.powerbi[0] && t.elements.some((e) => e.type === "view")))
    for (const it of c.items) {
      if (!it.num) continue;
      const named = visualList(it.fields.visual).flatMap((v) => c.views.filter((w) => w.url === v || w.url.replace(/[?#].*$/, "").endsWith(`/${v}`)).map((w) => w.box));
      const box = union([...named, ...[rect(nums(it.fields.box))].filter((b): b is Box => !!b)]);
      if (box) mark({ x: box.x - 0.03, y: box.y - 0.03, w: box.w + 0.06, h: box.h + 0.06 }, it.num, toneOf(it.fields.tone));
    }
  return out;
}

/** Below this part of its real size, a report's texts can no longer be read on a slide. */
export const MIN_SCALE = 0.6;

/**
 * What is wrong in how a slide explains a report, for the one who writes it: a part of the page too large to be read, a
 * visual that is not on the page, a frame outside the part shown, frames or views placed by hand.
 */
export function viewProblems(t: Template, c: SlideContent, zones: Zones): string[] {
  const out: string[] = [];
  const explained = c.items.filter((it) => it.num);
  const report = c.powerbi[0] ?? c.views.find((v) => PBI.test(v.url))?.url;
  if (!report || !explained.length) return out;
  const byHand = c.views.filter((v) => isVisualLink(v.url));
  if (byHand.length) out.push(`${byHand.length} visual(s) placed with @view: give the report page's link once on its own line (a layout with a "view" element) and name each item's visuals with @visual; the part shown, the frames and the numbers are then placed by the app`);
  if (c.images.some((i) => /\.svg([?#]|$)/i.test(i))) out.push("frames drawn in an SVG over the report: remove it, an item's @visual (or @zone: x,y,w,h in page pixels) draws its frame and number");
  const view = t.elements.find((e): e is Extract<Element, { type: "view" }> => e.type === "view");
  const page = c.powerbi[0];
  if (!view || !page) return out;
  const size = zones[pageLink(page)]?.page ?? zones[page]?.page;
  if (!size) return out;
  const missing = [...new Set([...explained.flatMap((it) => visualList(it.fields.visual)), ...cropVisuals(c)])].filter((v) => !zones[visualUrl(pageLink(page), v)]?.box);
  if (missing.length) out.push(`not on this report page: ${missing.join(", ")} (visual.name, SELECT name, type, title FROM visual WHERE page_id = …)`);
  const d = resolveSlide(t, c, zones).find((x): x is Extract<Drawn, { type: "powerbi" }> => x.type === "powerbi");
  if (!d || !explained.some((it) => it.fields.visual || it.fields.zone)) return out;
  const r = d.region ?? { x: 0, y: 0, w: 1, h: 1 };
  const scale = (d.w * SLIDE.dpi) / (r.w * size.w);
  const min = view.minScale ?? MIN_SCALE;
  if (scale < min - 0.005)
    out.push(`the part of the report shown (${Math.round(r.w * size.w)} × ${Math.round(r.h * size.h)} px) is drawn at ${Math.round(scale * 100)} % of its size: too large to be read (${Math.round(min * 100)} % at least). This layout shows ${Math.floor((view.w * SLIDE.dpi) / min)} × ${Math.floor((view.h * SLIDE.dpi) / min)} px at most: explain fewer visuals, close to each other, on this slide and the others on another one`);
  for (const it of explained) {
    const z = it.fields.visual ? union(visualList(it.fields.visual).map((v) => zones[visualUrl(pageLink(page), v)]?.box).filter(Boolean) as Box[]) : rect(nums(it.fields.zone));
    if (!z) continue;
    const b = z.w > 1 || z.h > 1 || z.x > 1 || z.y > 1 ? { x: z.x / size.w, y: z.y / size.h, w: z.w / size.w, h: z.h / size.h } : z;
    if (b.x < r.x - 0.005 || b.y < r.y - 0.005 || b.x + b.w > r.x + r.w + 0.005 || b.y + b.h > r.y + r.h + 0.005) out.push(`the frame of item ${it.num} (${it.title ?? it.text.slice(0, 40)}) is outside the part of the page shown: widen crop, or leave it out`);
  }
  return out;
}

/* ------------------------------------ HTML ------------------------------------ */

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
/** Inline markdown (bold, italic, code, links) as HTML. */
export const inlineHtml = (s: string) =>
  esc(s)
    .replace(/\*\*(.+?)\*\*/g, "<b>$1</b>")
    .replace(/(^|[^*])\*([^*]+)\*/g, "$1<i>$2</i>")
    .replace(/`([^`]+)`/g, "<code>$1</code>")
    .replace(/\[([^\]]+)\]\(([^)]+)\)/g, "<u>$1</u>");

/** A body's markdown (paragraphs, bullets) as HTML lines. */
function bodyHtml(md: string) {
  return md
    .split(/\n/)
    .filter((l) => l.trim())
    .map((l) => {
      const m = l.match(/^(\s*)(?:[-*+]|(\d+)[.)])\s+(.*)$/);
      if (!m) return `<p style="margin:0 0 0.35em">${inlineHtml(l.trim())}</p>`;
      const level = Math.min(2, Math.floor(m[1].length / 2));
      const mark = m[2] ? `${m[2]}.` : level ? "–" : "•";
      return `<p style="margin:0 0 0.35em;padding-left:${1.1 + level * 1.1}em;text-indent:-1.1em"><span style="display:inline-block;width:1.1em;text-indent:0">${mark}</span>${inlineHtml(m[3])}</p>`;
    })
    .join("");
}

/** `cropPowerbi`: a part of a page is drawn from the whole page's picture (`powerbi(url)` without region), cut by the HTML. */
export type HtmlOptions = { src: (src: string) => string; powerbi: (url: string, region?: Box) => string | undefined; zones?: Zones; scale?: number; layer?: "all" | "base" | "over"; cropPowerbi?: boolean };

const FONT = "'Futura Bk BT','Futura PT','Futura','Century Gothic','Questrial','Avenir',sans-serif";

/** One slide as HTML: a 1280 × 720 box (scaled by `scale`), its elements absolutely placed. */
export function slideHtml(t: Template, c: SlideContent, o: HtmlOptions) {
  const px = (v: number) => `${Math.round(v * SLIDE.dpi * 100) / 100}px`;
  const layer = o.layer ?? "all";
  const parts = resolveSlide(t, c, o.zones)
    .filter((d) => (layer === "all" ? true : layer === "over" ? (d.type === "shape" || d.type === "text") && d.over : !("over" in d && d.over)))
    .map((d) => {
      const box = `position:absolute;left:${px(d.x)};top:${px(d.y)};width:${px(d.w)};height:${px(d.h)};`;
      if (d.type === "shape") {
        const line = d.line ? `${d.line.width ?? 1}px ${d.line.dash ? "dashed" : "solid"} ${d.line.color ?? "#000"}` : "";
        if (d.shape === "line") return `<div style="${box}border-top:${line || `1px solid ${d.fill ?? "#000"}`};height:0"></div>`;
        return `<div style="${box}box-sizing:border-box;background:${d.fill ?? "transparent"};${line ? `border:${line};` : ""}${d.shadow ? "box-shadow:0 3px 8px rgba(0,0,0,.28);" : ""}border-radius:${d.shape === "ellipse" ? "50%" : d.shape === "roundRect" ? px(d.radius ?? 0.15) : "0"}"></div>`;
      }
      if (d.type === "image") return `<img src="${esc(o.src(d.src))}" style="${box}object-fit:${d.fit};${d.round ? "border-radius:50%;" : ""}" alt="">`;
      if (d.type === "powerbi") {
        // Cut in the page here: the page's one picture (fetched once) shown through the part's window.
        if (o.cropPowerbi && d.region) {
          const pic = o.powerbi(d.url);
          const r = d.region;
          const pct = (v: number) => `${Math.round(v * 1e5) / 1e3}%`;
          if (pic) return `<div data-powerbi="${esc(d.url)}" style="${box}overflow:hidden;background:#fff"><img src="${esc(pic)}" style="position:absolute;left:${pct(-r.x / r.w)};top:${pct(-r.y / r.h)};width:${pct(1 / r.w)};height:${pct(1 / r.h)};max-width:none" alt=""></div>`;
        }
        const pic = o.powerbi(d.url, d.region);
        return pic ? `<img src="${esc(pic)}" data-powerbi="${esc(d.url)}" style="${box}object-fit:contain;background:#fff" alt="">` : `<div data-powerbi="${esc(d.url)}" style="${box}background:#f4f4f5;border:1px dashed #d4d4d8;display:flex;align-items:center;justify-content:center;font:12px sans-serif;color:#71717a">Power BI view</div>`;
      }
      const s = d.style;
      const size = (s.size ?? 16) * (SLIDE.dpi / 72);
      const v = s.valign ?? "top";
      const inner = d.rich ? bodyHtml(d.text) : inlineHtml(d.text).replace(/\n/g, "<br>");
      const content = d.href ? `<a href="${esc(d.href)}" target="_blank" rel="noreferrer" style="color:inherit;text-decoration:underline">${inner}</a>` : inner;
      return `<div style="${box}display:flex;flex-direction:column;justify-content:${v === "middle" ? "center" : v === "bottom" ? "flex-end" : "flex-start"};${d.fill ? `background:${d.fill};` : ""}${s.rotate ? `transform:rotate(${s.rotate}deg);` : ""}overflow:hidden"><div style="font-family:${s.font ? `'${esc(s.font)}',` : ""}${FONT};font-size:${size}px;color:${s.color ?? "#000"};font-weight:${s.bold ? 700 : 400};font-style:${s.italic ? "italic" : "normal"};${s.underline ? "text-decoration:underline;" : ""}text-align:${s.align ?? "left"};${s.upper ? "text-transform:uppercase;" : ""}${s.spacing ? `letter-spacing:${s.spacing}px;` : ""}line-height:${s.lineHeight ?? 1.2}">${content}</div></div>`;
    });
  const scale = o.scale ?? 1;
  return `<div class="slide" style="position:relative;width:1280px;height:720px;overflow:hidden;background:${layer === "over" ? "transparent" : (t.background ?? "#fff")};transform:scale(${scale});transform-origin:0 0${layer === "over" ? ";pointer-events:none" : ""}">${parts.join("")}</div>`;
}

/** A whole document of slides (for pictures and the PDF): one 1280 × 720 page per slide. */
export function deckHtml(slides: string[]) {
  return `<!doctype html><html><head><meta charset="utf-8"><style>@page{size:1280px 720px;margin:0}body{margin:0}.page{width:1280px;height:720px;page-break-after:always;overflow:hidden}</style></head><body>${slides.map((s) => `<div class="page">${s}</div>`).join("")}</body></html>`;
}

/** The template a slide asks for (by id or name), else the first one. */
export const templateOf = (templates: Template[], name: string): Template => templates.find((t) => t.id === name) ?? templates.find((t) => t.name.toLowerCase() === name.toLowerCase()) ?? templates.find((t) => t.id === "content") ?? templates[0] ?? BLANK;
/** Drawn when no template exists at all: the title and the body. */
const BLANK: Template = { id: "blank", name: "Blank", elements: [{ type: "text", slot: "title", x: 0.6, y: 0.4, w: 12.13, h: 0.8, style: { size: 26 } }, { type: "text", slot: "body", x: 0.6, y: 1.5, w: 12.13, h: 5.4, style: { size: 16 } }] };

/** The slots a template takes (for the AI and the Layouts tab). */
export function templateSlots(t: Template) {
  const slots = new Set<string>();
  const walk = (els: Element[]) =>
    els.forEach((e) => {
      if (e.type === "items") {
        const inner = new Set<string>();
        for (const i of e.item) {
          if ("slot" in i && i.slot) inner.add(i.slot);
          if (i.when) inner.add(i.when.split("=")[0]);
          if (i.type === "text" && i.href) inner.add(i.href);
        }
        slots.add(`items (${[...inner].join(", ")})`);
      } else if (e.type === "view") slots.add("powerbi (page link) or image(s), marks from the items' visual / zone");
      else if (e.type === "table") slots.add("table (markdown)");
      else if ("slot" in e && e.slot) slots.add(e.slot);
    });
  walk(t.elements);
  return [...slots];
}

/** The content of a layout's preview: its own example, else a generic one. */
export function exampleFor(t: Template) {
  if (t.example) return t.example;
  const slots = JSON.stringify(t.elements);
  const lines = [`template: ${t.id}`, "---", `# ${t.name}`];
  if (slots.includes('"subtitle"')) lines.push("## A subtitle that frames the message");
  if (slots.includes('"items"')) lines.push("- Key figures", "- Monthly trend", "- Next steps");
  if (slots.includes('"body"')) lines.push("", "The message of the slide in one sentence.", "", "- A first point with **a figure**", "- A second point");
  return lines.join("\n");
}