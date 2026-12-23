/**
 * A presentation (templates × markdown content, shared/slides.ts) drawn on the server: pictures of its slides
 * and its PDF from the same HTML as the app (the headless browser: a second, no Microsoft call), and its
 * PowerPoint with native, editable shapes and texts (pptxgenjs). Pictures come from a public link, the template's
 * files (asset:…) or the app's files (file:…); a Power BI view is a picture of the report taken now, and in the PowerPoint the live report over it
 * (live.ts).
 */
import { readFile } from "node:fs/promises";
import { projectRow, resolvePath } from "../projects";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { filtersOf, parseLink, pbiFilters } from "@shared/links";
import { deckHtml, fitIn, isVisualLink, pageLink, parseSlides, resolveSlide, slideHtml, SLIDE, templateOf, zoneKeys, type Box, type Drawn, type Template, type TextStyle, type Zones } from "@shared/slides";
import { capturePage, captureReport, cropPicture, rasterize, renderHtml, renderPdfOf } from "../capture/browser";
import { readStoredFile } from "../files";
import { staticFile } from "../static";
import { resolveReport } from "../pbi/resolve";
import { layoutMedia } from "../presenter/deck";
import { settings } from "../settings";
import { CHROME, liveName, livePage, liveViews, MAX_LIVE, withLive, type LiveView } from "./live";
import { imageSize } from "./places";
import { zonesOf } from "./zones";

type Bytes = { data: Uint8Array; mime: string };
const pictures = new Map<string, Promise<Bytes | undefined>>();

const mimeOf = (b: Uint8Array, name = "") => (b[0] === 0x89 ? "image/png" : b[0] === 0xff ? "image/jpeg" : b[0] === 0x47 ? "image/gif" : /\.svg$/i.test(name) || new TextDecoder().decode(b.slice(0, 200)).includes("<svg") ? "image/svg+xml" : /\.webp$/i.test(name) ? "image/webp" : "image/png");

/** A picture's bytes from its source (kept for the session). */
/** A picture of a project (`project:<id>/<path>`: written by server/presenter/deck.ts from the deck's relative links). */
async function projectPicture(src: string): Promise<Bytes | undefined> {
  const m = src.match(/^project:(\d+)\/(.+)$/);
  if (!m) return undefined;
  const data = await readFile(resolvePath(projectRow(Number(m[1])), decodeURIComponent(m[2]))).catch(() => undefined);
  return data && { data: new Uint8Array(data), mime: mimeOf(new Uint8Array(data), m[2]) };
}

export function pictureOf(src: string): Promise<Bytes | undefined> {
  // A project's picture may change on the disk: read each time.
  if (src.startsWith("project:")) return projectPicture(src);
  if (!pictures.has(src)) {
    const p = (async () => {
      if (src.startsWith("asset:")) {
        const f = staticFile(`assets/template/${src.slice(6).replace(/[^\w.-]/g, "")}`);
        if (!f) return undefined;
        const data = new Uint8Array(await f.arrayBuffer());
        return { data, mime: mimeOf(data, src) };
      }
      if (src.startsWith("layout:")) {
        const f = layoutMedia(src.slice(7));
        if (!f) return undefined;
        const data = new Uint8Array(await f.arrayBuffer());
        return { data, mime: mimeOf(data, src) };
      }
      if (src.startsWith("file:")) {
        const f = await readStoredFile(src.slice(5));
        return { data: f.data, mime: f.ref.type || mimeOf(f.data) };
      }
      if (/^https?:\/\//.test(src)) {
        const r = await fetch(src, { signal: AbortSignal.timeout(15_000) });
        if (!r.ok) return undefined;
        const data = new Uint8Array(await r.arrayBuffer());
        return { data, mime: (r.headers.get("content-type") ?? "").split(";")[0] || mimeOf(data, src) };
      }
      return undefined;
    })().catch(() => undefined);
    pictures.set(src, p);
  }
  return pictures.get(src)!;
}

const dataUrl = (b: Bytes) => `data:${b.mime};base64,${Buffer.from(b.data).toString("base64")}`;

/** The part of a page a view shows, as a key (fractions of the page: x,y,w,h). */
export const regionKey = (r?: Box) => (r ? [r.x, r.y, r.w, r.h].map((n) => Math.round(n * 10000) / 10000).join(",") : "");

/*
 * Power BI views of slides. A report page is pictured once (whole, sharp: capturePage) and every slide on that page
 * — a part of it, a visual, its marks — is cut from that one picture: a deck loads each page once, whatever its
 * number of slides, and comes back to it at once. Pictures are kept an hour (`since`: taken again if older); a failure
 * is remembered 20 seconds (the slides asking meanwhile get its reason instead of loading the report again).
 */
const TTL = 60 * 60_000;
type Kept<T> = { at: number; value: Promise<T> };
const pagePictures = new Map<string, Kept<Buffer>>();
const cuts = new Map<string, Kept<Buffer>>();
const failures = new Map<string, { at: number; error: Error }>();

/** Kept for an hour (newer than `since`), else made — at most one making at a time per key. */
function kept<T>(map: Map<string, Kept<T>>, key: string, since: number, make: () => Promise<T>): Promise<T> {
  const hit = map.get(key);
  if (hit && Date.now() - hit.at < TTL && hit.at >= since) return hit.value;
  const failed = failures.get(key);
  if (failed && Date.now() - failed.at < 20_000 && failed.at >= since) return Promise.reject(failed.error);
  const entry: Kept<T> = { at: Date.now(), value: make() };
  map.set(key, entry);
  entry.value.catch((e) => {
    if (map.get(key) === entry) map.delete(key);
    failures.set(key, { at: Date.now(), error: e instanceof Error ? e : new Error(String(e)) });
  });
  return entry.value;
}

const reportOf = async (url: string) => {
  const l = parseLink(url);
  const id = l?.report ?? l?.bare;
  if (!id) throw new Error(`Not a Power BI report link: ${url}`);
  const r = await resolveReport({ id, groupId: l?.groupId, appId: l?.appId });
  return { ref: { id: r.id, groupId: r.groupId, appId: r.appId }, link: l! };
};

/** The visuals a page's last picture was taken without (still loading), by page. */
const unfinished = new Map<string, string[]>();
/** What the pictures of a deck's report pages lack, in words (none: nothing). */
export function lateVisuals(slides: { powerbi: string[]; views: { url: string }[] }[]): string[] {
  const pages = new Set(slides.flatMap((c) => [...c.powerbi, ...c.views.map((v) => v.url)]).map(pageLink));
  return [...pages].flatMap((p) => (unfinished.has(p) ? [`${unfinished.get(p)!.join(", ")} (page ${parseLink(p)?.page ?? p}) had not finished loading in Power BI when pictured`] : []));
}

/** A whole report page (its link; a visual's link gives its page), pictured once for all its slides. */
export function pagePicture(url: string, since = 0): Promise<Buffer> {
  const page = pageLink(url);
  return kept(pagePictures, page, since, async () => {
    const { ref, link } = await reportOf(page);
    // The page's size from the report's structure (when it reads): the frame is laid out before the page draws.
    const size = (await zonesOf([page]).catch(() => ({}) as Zones))[page]?.page;
    try {
      const shot = await capturePage(ref, { page: link.page ? decodeURIComponent(link.page) : undefined, size, filters: pbiFilters(filtersOf(page)) });
      // A visual that did not finish is said, never passed for a good picture; the page is taken again next time.
      if (shot.notDrawn?.length) unfinished.set(page, shot.notDrawn.map((v: { title?: string; type: string }) => v.title ?? v.type)), setTimeout(() => (pagePictures.delete(page), cuts.clear()), 60_000).unref?.();
      else unfinished.delete(page);
      return shot.png;
    } catch (e) {
      throw new Error(`Could not picture the Power BI page: ${e instanceof Error ? e.message : String(e)}`);
    }
  });
}

/**
 * A Power BI view of a slide: a report page, a part of it (`region`, fractions of the page), or a visual (by its
 * link) — cut from its page's picture. A visual the report's structure does not place is pictured alone.
 */
export async function powerbiPicture(url: string, region?: Box, since = 0): Promise<Buffer> {
  const l = parseLink(url);
  if (l?.visual && !region) {
    const box = (await zonesOf([url]).catch(() => ({}) as Zones))[url]?.box;
    if (box) region = box;
    else
      return kept(cuts, url, since, async () => {
        const { ref, link } = await reportOf(url);
        return (await captureReport(ref, { page: link.page, visual: link.visual, filters: pbiFilters(filtersOf(url)), width: 1600, height: 900 })).png;
      });
  }
  const page = await pagePicture(url, since);
  if (!region || (region.x <= 0 && region.y <= 0 && region.w >= 1 && region.h >= 1)) return page;
  const key = `${pageLink(url)}|${regionKey(region)}`;
  // A cut is as old as its page's picture: a page taken again makes its cuts again.
  return kept(cuts, key, Math.max(since, pagePictures.get(pageLink(url))?.at ?? 0), () => cropPicture(page, region!));
}

/**
 * Every picture of the slides as data (for the HTML drawn on the server). `powerbiWithin`: the Power BI views not
 * pictured in that many ms are drawn as grey boxes (their pictures go on being taken, kept for the next time).
 */
async function inlined(markdown: string, templates: Template[], powerbiWithin?: number) {
  const slides = parseSlides(markdown);
  const zones = await zonesOf(slides.flatMap(zoneKeys));
  const src = new Map<string, string>();
  const pbi = new Map<string, string>();
  let late = 0;
  const deadline = powerbiWithin === undefined ? undefined : new Promise<"late">((r) => setTimeout(() => r("late"), powerbiWithin).unref?.());
  await Promise.all(
    slides.flatMap((c) =>
      resolveSlide(templateOf(templates, c.template), c, zones).map(async (d) => {
        if (d.type === "image" && !src.has(d.src)) {
          const b = await pictureOf(d.src);
          if (b) src.set(d.src, dataUrl(b));
        }
        const key = d.type === "powerbi" ? `${d.url}|${regionKey(d.region)}` : "";
        if (d.type === "powerbi" && !pbi.has(key)) {
          pbi.set(key, "");
          const taking = powerbiPicture(d.url, d.region).catch(() => undefined);
          const png = deadline ? await Promise.race([taking, deadline]) : await taking;
          if (png === "late") late++;
          else if (png) pbi.set(key, `data:image/png;base64,${png.toString("base64")}`);
        }
      }),
    ),
  );
  return { slides, zones, late, html: (n: number) => slideHtml(templateOf(templates, slides[n].template), slides[n], { src: (s) => src.get(s) ?? s, powerbi: (u, r) => pbi.get(`${u}|${regionKey(r)}`) || undefined, zones }) };
}

/** Pictures of slides (1-based; all when none given). */
export async function slidePictures(markdown: string, templates: Template[], numbers?: number[], width = 1280, powerbiWithin?: number) {
  const { slides, html, late } = await inlined(markdown, templates, powerbiWithin);
  const wanted = (numbers?.length ? numbers : slides.map((_, i) => i + 1)).filter((n) => n >= 1 && n <= slides.length);
  const out: Buffer[] = [];
  void width;
  for (const n of wanted) out.push(await renderHtml(deckHtml([html(n - 1)]), 1280, 720));
  return { pictures: out, numbers: wanted, count: slides.length, late };
}

/** The presentation as a PDF: one page per slide, as the app draws it. */
export async function deckPdf(markdown: string, templates: Template[]) {
  const { slides, html } = await inlined(markdown, templates);
  return renderPdfOf(deckHtml(slides.map((_, i) => html(i))), { width: "1280px", height: "720px" });
}

/* --------------------------------- PowerPoint --------------------------------- */

const hex = (c?: string) => (c ?? "#000000").replace("#", "").slice(0, 6).toUpperCase();

/** Inline markdown as pptxgenjs runs (bold, italic, links). */
function runs(text: string, base: Record<string, unknown>) {
  const out: { text: string; options: Record<string, unknown> }[] = [];
  const re = /\*\*(.+?)\*\*|(^|[^*])\*([^*]+)\*|\[([^\]]+)\]\(([^)]+)\)/g;
  let at = 0;
  for (const m of text.matchAll(re)) {
    const start = m.index! + (m[2]?.length ?? 0);
    if (start > at) out.push({ text: text.slice(at, start), options: { ...base } });
    if (m[1]) out.push({ text: m[1], options: { ...base, bold: true } });
    else if (m[3]) out.push({ text: m[3], options: { ...base, italic: true } });
    else out.push({ text: m[4], options: { ...base, hyperlink: { url: m[5] } } });
    at = m.index! + m[0].length;
  }
  if (at < text.length) out.push({ text: text.slice(at), options: { ...base } });
  return out.length ? out : [{ text: "", options: base }];
}

function textOptions(s: TextStyle) {
  return { fontFace: s.font ?? "Futura Bk BT", fontSize: s.size ?? 16, color: hex(s.color), bold: s.bold, italic: s.italic, underline: s.underline ? { style: "sng" } : undefined, rotate: s.rotate && (s.rotate + 360) % 360, align: s.align ?? "left", valign: s.valign ?? "top", charSpacing: s.spacing, margin: 0, /** A CSS line height of 1.2 is PowerPoint's single spacing. */ lineSpacingMultiple: Math.round(((s.lineHeight ?? 1.2) / 1.2) * 100) / 100 };
}

/**
 * A picture in its box as the app draws it: `cover` cut to the box's proportions, `contain` the largest that fits.
 * (pptxgenjs takes the given size for the picture's own: left to it, the picture is stretched.)
 */
function placed(data: Uint8Array, box: Box, fit: "cover" | "contain") {
  const size = imageSize(data);
  if (!size?.w || !size.h) return box;
  if (fit === "contain") return fitIn(box, size);
  return { ...box, w: size.w / 100, h: size.h / 100, sizing: { type: "cover" as const, w: box.w, h: box.h } };
}

/**
 * pptxgenjs writes a paragraph's settings again before each of its runs: a line with a bold word loses its bullet (and
 * the file is not valid). Only the settings at the start of each paragraph are kept.
 */
async function oneParagraphEach(pptx: Uint8Array): Promise<Buffer> {
  const zip = await JSZip.loadAsync(pptx);
  for (const path of Object.keys(zip.files).filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))) {
    const xml = await zip.file(path)!.async("string");
    zip.file(path, xml.replace(/(<\/a:r>)\s*<a:pPr(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:pPr>)/g, "$1"));
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/**
 * The slide's elements as PowerPoint should stack them: a picture over the whole slide (marks drawn as one overlay)
 * goes under the first text, else every click in PowerPoint selects it and no text can be changed.
 */
function stacked(drawn: Drawn[]) {
  const first = drawn.findIndex((d) => d.type === "text");
  const covers = (d: Drawn, i: number) => i > first && d.type === "image" && d.w * d.h >= 0.9 * SLIDE.w * SLIDE.h;
  if (first < 0 || !drawn.some(covers)) return drawn;
  return [...drawn.slice(0, first), ...drawn.filter(covers), ...drawn.slice(first).filter((d, i) => !covers(d, i + first))];
}

type Slide = ReturnType<PptxGenJS["addSlide"]>;
/**
 * A part of a report page as the live page itself: placed so that the part falls exactly on `box`, the rest off the
 * slide or under masks of the slide's color. Drawn before everything else on the slide, which then lies over it.
 */
export function addZone(slide: Slide, addins: LiveView[], o: { view: LiveView; png: Buffer; box: Box; region?: Box; background?: string; masks?: boolean }) {
  const r = o.region ?? { x: 0, y: 0, w: 1, h: 1 };
  const page = { x: o.box.x - (r.x / r.w) * o.box.w, y: o.box.y - (r.y / r.h) * o.box.h, w: o.box.w / r.w, h: o.box.h / r.h };
  slide.addImage({ data: `data:image/png;base64,${o.png.toString("base64")}`, ...page, objectName: liveName(addins.length) });
  addins.push({ ...o.view, grow: { w: CHROME.right, h: CHROME.bottom } });
  if (o.masks === false) return;
  // A little wider than the page: its own edges are covered too.
  const [x0, y0] = [Math.max(0, page.x - 0.04), Math.max(0, page.y - 0.04)];
  const [x1, y1] = [Math.min(SLIDE.w, page.x + page.w + CHROME.right + 0.04), Math.min(SLIDE.h, page.y + page.h + CHROME.bottom + 0.04)];
  const b = o.box;
  // (The two sides are full height: no thin line of the report shows between two masks.)
  const masks = [
    { x: x0, y: y0, w: x1 - x0, h: b.y - y0 },
    { x: x0, y: b.y + b.h, w: x1 - x0, h: y1 - b.y - b.h },
    { x: x0, y: y0, w: b.x - x0, h: y1 - y0 },
    { x: b.x + b.w, y: y0, w: x1 - b.x - b.w, h: y1 - y0 },
  ];
  masks.forEach((m, i) => m.w > 0.005 && m.h > 0.005 && slide.addShape("rect", { ...m, fill: { color: hex(o.background ?? "#FFFFFF") }, line: { type: "none" } as never, objectName: `Report mask ${i + 1}` }));
}

async function captured(take: () => Promise<Buffer>) {
  try {
    return await take();
  } catch (e) {
    throw new Error(`Could not capture Power BI for the presentation: ${e instanceof Error ? e.message : String(e)}`);
  }
}

const meets = (a: Box, b: Box) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
/**
 * The live page goes under the whole slide: what the layout draws behind the view (a panel) is cut around it, so that it
 * does not hide it. Undefined when that is not possible (a picture behind the view, two views).
 */
function aroundZone(drawn: Drawn[]): { view: Extract<Drawn, { type: "powerbi" }>; rest: Drawn[] } | undefined {
  const at = drawn.findIndex((d) => d.type === "powerbi");
  const view = drawn[at];
  if (view?.type !== "powerbi" || drawn.some((d, i) => i !== at && d.type === "powerbi") || (isVisualLink(view.url) && !view.region)) return undefined;
  const rest: Drawn[] = [];
  for (const [i, d] of drawn.entries()) {
    if (i === at) continue;
    const behind = i < at && d.type !== "powerbi" && meets(d, view);
    if (!behind || (d.type === "shape" && !d.fill) || (d.type === "text" && !d.fill)) rest.push(d);
    else if (d.type !== "shape") return undefined;
    else {
      const [r, b] = [view.x + view.w, view.y + view.h];
      const strips = [{ x: d.x, y: d.y, w: d.w, h: view.y - d.y }, { x: d.x, y: b, w: d.w, h: d.y + d.h - b }, { x: d.x, y: Math.max(d.y, view.y), w: view.x - d.x, h: Math.min(b, d.y + d.h) - Math.max(d.y, view.y) }, { x: r, y: Math.max(d.y, view.y), w: d.x + d.w - r, h: Math.min(b, d.y + d.h) - Math.max(d.y, view.y) }];
      for (const s of strips) if (s.w > 0.005 && s.h > 0.005) rest.push({ ...s, type: "shape", shape: "rect", fill: d.fill });
      if (d.line) rest.push({ ...d, fill: undefined, shadow: undefined });
    }
  }
  return { view, rest };
}

/** `live`: the Power BI views as Power BI's add-in (else pictures only). */
export async function deckPptx(markdown: string, templates: Template[], title = "Presentation", { live = true, mode }: { live?: boolean; mode?: "zone" | "visuals" } = {}): Promise<Buffer> {
  const addins: LiveView[] = [];
  const zoned = live && (mode ?? (await settings()).powerbi.pptx) === "zone";
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "WIDE", width: SLIDE.w, height: SLIDE.h });
  pptx.layout = "WIDE";
  pptx.title = title;
  const slides = parseSlides(markdown);
  const zones = await zonesOf(slides.flatMap(zoneKeys));
  for (const c of slides) {
    const t = templateOf(templates, c.template);
    const slide = pptx.addSlide();
    if (t.background) slide.background = { color: hex(t.background) };
    let drawn = stacked(resolveSlide(t, c, zones));
    const zone = zoned ? aroundZone(drawn) : undefined;
    const page = zone && (await livePage(zone.view.url).catch(() => undefined));
    if (zone && page) {
      const { view } = zone;
      drawn = zone.rest;
      addZone(slide, addins, { view: page, png: await captured(() => pagePicture(view.url)), box: view.region ? view : view.page ? fitIn(view, view.page) : view, region: view.region, background: t.background });
    }
    for (const d of drawn) {
      const box = { x: d.x, y: d.y, w: Math.max(0.01, d.w), h: Math.max(0.01, d.h) };
      if (d.type === "shape") {
        if (d.shape === "line") slide.addShape("line", { ...box, h: 0, line: { color: hex(d.line?.color ?? d.fill), width: d.line?.width ?? 1 } });
        else slide.addShape(d.shape === "ellipse" ? "ellipse" : d.shape === "roundRect" ? "roundRect" : "rect", { ...box, fill: d.fill ? { color: hex(d.fill) } : { type: "none" } as never, line: d.line ? { color: hex(d.line.color), width: d.line.width ?? 1, ...(d.line.dash && { dashType: "dash" }) } : { type: "none" } as never, ...(d.shadow && { shadow: { type: "outer", color: "000000", opacity: 0.3, blur: 6, offset: 3, angle: 90 } }), ...(d.shape === "roundRect" && { rectRadius: Math.min(0.5, (d.radius ?? 0.15) / Math.min(box.w, box.h)) }) });
      } else if (d.type === "text") {
        const o = textOptions(d.style);
        if (d.fill) slide.addShape("rect", { ...box, fill: { color: hex(d.fill) }, line: { type: "none" } as never });
        const value = d.style.upper ? d.text.toUpperCase() : d.text;
        const link = d.href ? { hyperlink: { url: d.href }, color: hex(d.style.color), underline: { style: "sng" } } : {};
        if (!d.rich) slide.addText(runs(value, link) as never, { ...box, ...o, fit: "shrink" } as never);
        else {
          const paragraphs = value.split("\n").filter((l) => l.trim()).flatMap((line, i, all) => {
            const m = line.match(/^(\s*)(?:([-*+])|(\d+)[.)])\s+(.*)$/);
            const level = m ? Math.min(2, Math.floor(m[1].length / 2)) : 0;
            const parts = runs(m ? m[4] : line.trim(), link);
            parts[0].options = { ...parts[0].options, ...(m ? { bullet: m[3] ? { type: "number", numberStartAt: Number(m[3]), indent: Math.round((d.style.size ?? 16) * 1.5) } : { code: level ? "2013" : "2022", indent: Math.round((d.style.size ?? 16) * 1.1) }, indentLevel: level } : {}), paraSpaceAfter: Math.round((d.style.size ?? 16) * 0.35) };
            if (i < all.length - 1) parts[parts.length - 1].options.breakLine = true;
            return parts;
          });
          slide.addText(paragraphs as never, { ...box, ...o, fit: "shrink" } as never);
        }
      } else if (d.type === "image") {
        const b = await pictureOf(d.src);
        if (!b) throw new Error(`Could not load presentation image: ${d.src}`);
        const data = /svg|webp|avif/.test(b.mime) ? await rasterize(b.data, b.mime, 1600) : Buffer.from(b.data);
        const mime = /svg|webp|avif/.test(b.mime) ? "image/png" : b.mime;
        slide.addImage({ data: `data:${mime};base64,${data.toString("base64")}`, ...placed(data, box, d.fit), ...(d.round && { rounding: true }) });
      } else {
        const png = await captured(() => powerbiPicture(d.url, d.region));
        // A view that cannot be live stays a picture (its report not in the library, too many visuals).
        const views = live ? await liveViews(d.url, d.region).catch(() => []) : [];
        const fits = addins.length + views.length <= MAX_LIVE ? views : [];
        const whole = fits.length === 1 && !fits[0].region;
        slide.addImage({ data: `data:image/png;base64,${png.toString("base64")}`, ...placed(png, box, "contain"), hyperlink: { url: d.url }, ...(whole && { objectName: liveName(addins.length) }) });
        if (whole) addins.push(fits[0]);
        else
          for (const v of fits) {
            const part = await powerbiPicture(d.url, v.region);
            slide.addImage({ data: `data:image/png;base64,${part.toString("base64")}`, x: box.x + v.at.x * box.w, y: box.y + v.at.y * box.h, w: v.at.w * box.w, h: v.at.h * box.h, hyperlink: { url: d.url }, objectName: liveName(addins.length) });
            addins.push(v);
          }
      }
    }
    if (c.notes) slide.addNotes(c.notes);
  }
  return withLive(await oneParagraphEach((await pptx.write({ outputType: "nodebuffer" })) as Buffer), addins);
}

