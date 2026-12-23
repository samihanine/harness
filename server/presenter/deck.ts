/**
 * A presentation of a project: `<Name>-presenter.md` (slides as markdown, `---` between them, `template: <layout>` as a
 * slide's first line, Power BI views as links) and its own layouts in `<Name>-layout/` (one JSON per layout: elements
 * placed in inches, as shared/slides.ts draws them). The Library's layouts are used by their key, name or L<id>. The
 * app, the PDF, the PowerPoint and the pictures the AI looks at are made from this (server/slides/render.ts).
 */
import { existsSync } from "node:fs";
import { readdir, readFile } from "node:fs/promises";
import { join } from "node:path";
import { baseName, layoutFolder } from "@shared/files";
import { slideBlocks, slideContent, type Element, type Template } from "@shared/slides";
import { DATA_DIR } from "../settings";
import { currentUserId, row, rows } from "../db";
import { templateOfRows } from "../db/layouts";
import { resolvePath, type ProjectRow } from "../projects";

/** Pictures of layouts (`layout:<file>`), e.g. those read from a PowerPoint. */
export const MEDIA = join(DATA_DIR, "layouts");
export function layoutMedia(name: string) {
  const safe = name.replace(/[^\w.-]/g, "");
  const file = Bun.file(join(MEDIA, safe));
  return safe && file.size ? file : undefined;
}

/** A Library layout's template (the engine's form) by its row id. */
export function layoutTemplate(id: number): Template | undefined {
  const l = row<Record<string, any>>("SELECT * FROM layout WHERE id = ?", id);
  if (!l) return undefined;
  return templateOfRows(l as any, rows("SELECT * FROM layout_element WHERE layout_id = ? ORDER BY position, id", id) as any);
}

/** A Library layout by L<id>, key or name (the user's own first). */
function libraryTemplate(name: string): Template | undefined {
  const id = name.match(/^L(\d+)$/)?.[1];
  const found = row<{ id: number }>(`SELECT id FROM layout WHERE (public = 1 OR builtin = 1 OR owner_id = ?1) AND ${id ? "id = ?2" : "(key = ?2 OR lower(name) = lower(?2))"} ORDER BY owner_id = ?1 DESC, builtin LIMIT 1`, currentUserId(), id ? Number(id) : name);
  return found && layoutTemplate(found.id);
}

const TYPES = new Set(["text", "shape", "image", "powerbi", "view", "table", "items"]);
/** A layout file's content, checked (what is wrong is said with its place). */
export function layoutOf(text: string, key: string): Template {
  let t: Partial<Template>;
  try {
    t = JSON.parse(text.replace(/^\uFEFF/, ""));
  } catch (e) {
    throw new Error(`layout ${key}: not valid JSON (${e instanceof Error ? e.message : e})`);
  }
  if (!Array.isArray(t.elements)) throw new Error(`layout ${key}: "elements" must be a list`);
  const check = (els: Element[], at: string) =>
    els.forEach((e, i) => {
      if (!e || !TYPES.has(e.type)) throw new Error(`layout ${key}: ${at}[${i}].type "${(e as { type?: string })?.type}" is not one of ${[...TYPES].join(", ")}`);
      for (const k of ["x", "y", "w", "h"] as const) if (typeof (e as Record<string, unknown>)[k] !== "number") throw new Error(`layout ${key}: ${at}[${i}].${k} must be a number (inches)`);
      if (e.type === "items") {
        if (!Array.isArray(e.item)) throw new Error(`layout ${key}: ${at}[${i}].item must be a list of elements`);
        check(e.item, `${at}[${i}].item`);
      }
    });
  check(t.elements, "elements");
  return { ...(t as Template), id: key, name: t.name || key };
}

/** The layouts next to a presentation, by file name; those that cannot be read, with why. */
export async function ownLayouts(project: ProjectRow, deck: string) {
  const dir = resolvePath(project, layoutFolder(deck));
  const layouts: Template[] = [];
  const errors: string[] = [];
  for (const n of (await readdir(dir).catch(() => [] as string[])).filter((x) => /\.json$/i.test(x)).sort()) {
    try {
      layouts.push(layoutOf(await readFile(join(dir, n), "utf8"), n.replace(/\.json$/i, "")));
    } catch (e) {
      errors.push(e instanceof Error ? e.message : String(e));
    }
  }
  return { layouts, errors };
}

const folder = (path: string) => path.split("/").slice(0, -1).join("/");
/** A picture written relative to the deck (or to its layout) as the engine's source. */
function sourceOf(project: ProjectRow, from: string, src: string) {
  if (/^(https?:|asset:|file:|layout:|project:|data:)/.test(src)) return src;
  const parts = (src.startsWith("/") ? "" : folder(from)).split("/").filter(Boolean);
  for (const p of decodeURIComponent(src).split("/")) p === ".." ? parts.pop() : p && p !== "." && parts.push(p);
  return `project:${project.id}/${parts.map(encodeURIComponent).join("/")}`;
}

const PICTURE = /\.(png|jpe?g|svg|gif|webp|avif)$/i;
/** A picture named by an item (`@icon: access`, `@photo: images/a.png`): a file next to the deck, else one of its layouts' (any picture type). */
function itemPicture(project: ProjectRow, path: string, src: string) {
  const near = [folder(path), src].filter(Boolean).join("/");
  const inLayout = `${layoutFolder(path)}/${src}`;
  const names = PICTURE.test(src) ? [near, inLayout] : /^[\w-]+$/.test(src) ? ["svg", "png"].map((x) => `${inLayout}.${x}`) : [];
  const there = (p: string) => {
    try {
      return existsSync(resolvePath(project, p));
    } catch {
      return false;
    }
  };
  const found = names.find(there);
  return found && sourceOf(project, "", found.replace(/ /g, "%20"));
}

/** The deck as the engine takes it: its markdown, the layouts it uses, and what is wrong. */
export async function projectDeck(project: ProjectRow, path: string, text?: string) {
  const source = text ?? (await readFile(resolvePath(project, path), "utf8")).replace(/^\uFEFF/, "");
  const { layouts, errors } = await ownLayouts(project, path);
  const markdown = source
    .replace(/(!\[[^\]]*\]\()([^)\s]+)/g, (_, a, src) => `${a}${sourceOf(project, path, src)}`)
    .replace(/^(@(?:icon|image|photo|picture|logo)\s*:\s*)([^\s:][^\n:]*?)[ \t]*$/gm, (all, a, src) => {
      const found = itemPicture(project, path, src);
      return found ? `${a}${found}` : all;
    })
    .replace(/^(image\s*:\s*)(\S.*)$/gim, (_, a, src) => `${a}${sourceOf(project, path, String(src).trim().replace(/ /g, "%20"))}`);
  const own = layouts.map((l) => ({ ...l, elements: withSources(l.elements, (src) => sourceOf(project, `${layoutFolder(path)}/x`, src)) }));
  const templates = [...own];
  const slides = slideBlocks(markdown);
  slides.forEach((b, i) => {
    const name = slideContent(b).template || "content";
    if (templates.some((t) => t.id === name)) return;
    const t = libraryTemplate(name);
    if (t) templates.push({ ...t, id: name });
    else errors.push(`slide ${i + 1}: no layout "${name}" (neither in ${layoutFolder(path)}/ nor in the Library)`);
  });
  if (!templates.length) {
    const t = libraryTemplate("content");
    if (t) templates.push(t);
  }
  return { title: baseName(path), markdown, templates, own: own.map((t) => t.id), count: slides.length, errors };
}

const withSources = (els: Element[], f: (src: string) => string): Element[] =>
  els.map((e) => ({ ...e, ...("src" in e && e.src ? { src: f(e.src) } : {}), ...(e.type === "items" ? { item: withSources(e.item, f) } : {}) }) as Element);
