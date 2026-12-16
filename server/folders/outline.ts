/**
 * What the AI reads of a report folder before opening files: a short outline (pages, visuals with their type, title,
 * place and fields, report measures, each with its file), and the checks of a write — JSON that parses, fields that
 * exist in the model or the report's measures, known visual types, pages listed in pages.json, visuals in the page,
 * not overlapping. JSON patches let the AI change one value of a file without writing it whole.
 */
import { fieldText } from "../pbi/rows";
import { layoutProblems } from "../pbi/layout";
import type { ModelInfo } from "../pbi/model";
import type { FileContent } from "./store";

type Json = Record<string, any>;

export const parseJson = (text: string | undefined, path: string): Json => {
  try {
    return JSON.parse((text ?? "").replace(/^﻿/, ""));
  } catch (e) {
    throw new Error(`${path} is not valid JSON: ${e instanceof Error ? e.message : e}`);
  }
};

const literal = (e: any): string | undefined => {
  const v = e?.expr?.Literal?.Value;
  return typeof v === "string" ? v.replace(/^'(.*)'$/s, "$1").replace(/''/g, "'") : undefined;
};

export type PageInfo = { dir: string; name: string; displayName: string; width: number; height: number; hidden: boolean; visuals: VisualInfo[] };
export type VisualInfo = { path: string; name: string; type: string; title?: string; x: number; y: number; z: number; width: number; height: number; hidden: boolean; group?: string; fields: string[]; text?: string };

/** The report's pages and visuals from its files (PBIR), in the report's page order. */
export function readStructure(files: FileContent[]) {
  const byPath = new Map(files.map((f) => [f.path, f]));
  const json = (path: string) => {
    try {
      return byPath.has(path) ? parseJson(byPath.get(path)!.text, path) : undefined;
    } catch {
      return undefined;
    }
  };
  const order: string[] = json("definition/pages/pages.json")?.pageOrder ?? [];
  const pages: PageInfo[] = [];
  for (const f of files) {
    const m = f.path.match(/^(definition\/pages\/[^/]+)\/page\.json$/);
    const p = m && json(f.path);
    if (!p) continue;
    pages.push({ dir: m![1], name: p.name, displayName: p.displayName ?? p.name, width: p.width ?? 1280, height: p.height ?? 720, hidden: p.visibility === "HiddenInViewMode", visuals: [] });
  }
  pages.sort((a, b) => (order.indexOf(a.name) + 1 || 999) - (order.indexOf(b.name) + 1 || 999));
  for (const page of pages)
    for (const f of files.filter((x) => x.path.startsWith(`${page.dir}/visuals/`) && x.path.endsWith("/visual.json"))) {
      const v = json(f.path);
      if (!v) continue;
      const fields = Object.entries<any>(v.visual?.query?.queryState ?? {}).map(([role, s]) => `${role}=${(s.projections ?? []).map((p: Json) => fieldText(p.field) + (p.active === false ? " (off)" : "")).join(", ")}`);
      const text = v.visual?.objects?.general?.[0]?.properties?.paragraphs?.map((p: Json) => (p.textRuns ?? []).map((r: Json) => r.value).join("")).join(" / ");
      const pos = v.position ?? {};
      page.visuals.push({
        path: f.path,
        name: v.name,
        type: v.visual?.visualType ?? (v.visualGroup ? "group" : "?"),
        title: literal(v.visual?.visualContainerObjects?.title?.[0]?.properties?.text) ?? v.visualGroup?.displayName,
        x: Math.round(pos.x ?? 0), y: Math.round(pos.y ?? 0), z: pos.z ?? 0, width: Math.round(pos.width ?? 0), height: Math.round(pos.height ?? 0),
        hidden: !!v.isHidden,
        group: v.parentGroupName,
        fields,
        text: text ? String(text).slice(0, 80) : undefined,
      });
    }
  for (const p of pages) p.visuals.sort((a, b) => a.y - b.y || a.x - b.x);
  const ext = json("definition/reportExtensions.json");
  const measures = (ext?.entities ?? []).flatMap((e: Json) => (e.measures ?? []).map((m: Json) => ({ table: e.name, name: m.name as string, expression: String(m.expression ?? "") })));
  return { pages, measures };
}

const MAX_OUTLINE = 12_000;

/** The outline the AI starts from: every page (or one), its visuals, the report measures. */
/** The files that are not pages or visuals, by folder (a folder of many files is counted, not listed). */
function otherFiles(files: FileContent[]) {
  const others = files.filter((f) => !/\/(page|visual)\.json$/.test(f.path)).map((f) => f.path);
  const byDir = new Map<string, string[]>();
  for (const p of others) {
    const dir = p.includes("/") ? p.slice(0, p.lastIndexOf("/") + 1) : "";
    byDir.set(dir, [...(byDir.get(dir) ?? []), p]);
  }
  return [...byDir].map(([dir, ps]) => (ps.length > 4 && dir ? `${dir} (${ps.length} files)` : ps.join(", "))).join(", ") || "-";
}

/** The bookmarks by display name, in one line. */
function bookmarkNames(files: FileContent[]) {
  const names = files.filter((f) => /^definition\/bookmarks\/[^/]+\.bookmark\.json$/.test(f.path) && f.text).map((f) => {
    const file = f.path.split("/").pop()!.replace(/\.bookmark\.json$/, "");
    try {
      const name = JSON.parse(f.text!).displayName;
      return name ? `"${name}" (${file})` : file;
    } catch {
      return file;
    }
  });
  const shown = names.slice(0, 60).join(", ");
  return names.length ? `\nBookmarks (definition/bookmarks/<name>.bookmark.json): ${shown}${names.length > 60 ? `, +${names.length - 60}` : ""}` : "";
}

export function outline(files: FileContent[], o: { page?: string; name?: string } = {}) {
  if (files.some((f) => f.path === "report.json") && !files.some((f) => f.path.startsWith("definition/"))) return "This folder is in the old report format (one report.json): convert it to PBIR first (the Builder's \"Convert to PBIR\" button) to work on it.";
  const { pages, measures } = readStructure(files);
  const chosen = o.page ? pages.filter((p) => [p.name, p.displayName].some((n) => n.toLowerCase() === o.page!.toLowerCase())) : pages;
  if (o.page && !chosen.length) throw new Error(`No page "${o.page}". Pages: ${pages.map((p) => `"${p.displayName}" (${p.name})`).join(", ")}.`);
  const head = `${o.name ? `Report "${o.name}": ` : ""}${pages.length} page(s), ${pages.reduce((n, p) => n + p.visuals.length, 0)} visual(s). Other files: ${otherFiles(files)}.`;
  const line = (v: PageInfo["visuals"][number], fields: boolean) =>
    `\n- ${v.type}${v.title ? ` "${v.title}"` : ""} ${v.name} @${v.x},${v.y} ${v.width}×${v.height} z${v.z}${v.hidden ? " hidden" : ""}${v.group ? ` in ${v.group}` : ""}${fields && v.fields.length ? ` | ${v.fields.join(" | ")}` : ""}${fields && v.text ? ` | text: ${v.text}` : ""}`;
  const pageText = (p: PageInfo, detail: "all" | "places" | "none") => {
    const top = `\nPage "${p.displayName}" — ${p.dir}/page.json (name ${p.name}, ${p.width}×${p.height}${p.hidden ? ", hidden" : ""}), ${p.visuals.length} visual(s)`;
    return detail === "none" ? top : top + p.visuals.map((v) => line(v, detail === "all")).join("");
  };
  // as much as fits: every visual with its fields, else every visual's place (fields: outline one page), else the pages
  let body = chosen.map((p) => pageText(p, "all")).join("");
  if (body.length > MAX_OUTLINE) {
    body = chosen.map((p) => pageText(p, "places")).join("");
    body = body.length > MAX_OUTLINE * 2 ? chosen.map((p) => pageText(p, "none")).join("") + "\n(Too long to show every visual: outline one page at a time with `page`.)" : body + "\n(Fields left out to keep it short: outline one page with `page`, or read the visual.json files.)";
  }
  const bookmarks = bookmarkNames(files);
  const ms = measures.length ? `\nReport measures (definition/reportExtensions.json): ${measures.map((m: Json) => `'${m.table}'[${m.name}]`).join(", ")}` : "";
  return `${head}${body}${ms}${bookmarks}\nVisual files: <page dir>/visuals/<visual name>/visual.json. Read many files at once with patterns (definition/pages/<page>/visuals/*/visual.json + a pointer).`;
}

/* ------------------------------------------ Patches ------------------------------------------ */

export type PatchOp = { op: "set" | "remove" | "merge" | "append"; pointer: string; value?: unknown };

const tokens = (pointer: string) => (pointer === "" || pointer === "/" ? [] : pointer.replace(/^\//, "").split("/").map((t) => t.replace(/~1/g, "/").replace(/~0/g, "~")));

/** JSON pointer changes (RFC 6901 paths): set a value (parents made), remove it, merge an object into it, append to an array. */
export function applyPatch(doc: Json, ops: PatchOp[], path = "the file"): Json {
  const root = structuredClone(doc);
  for (const op of ops) {
    const keys = tokens(op.pointer);
    if (!keys.length) {
      if (op.op === "merge" && op.value && typeof op.value === "object") Object.assign(root, op.value);
      else throw new Error(`${path}: a patch needs a pointer below the root (e.g. /visual/objects).`);
      continue;
    }
    let at: any = root;
    for (const [i, k] of keys.slice(0, -1).entries()) {
      if (at[k] === undefined || at[k] === null) {
        if (op.op === "remove") break;
        at[k] = /^\d+$/.test(keys[i + 1]) ? [] : {};
      }
      at = at[k];
      if (typeof at !== "object") throw new Error(`${path}: ${op.pointer} goes through a value that is not an object.`);
    }
    const last = keys[keys.length - 1];
    const key = Array.isArray(at) && last === "-" ? at.length : last;
    if (op.op === "set") at[key] = op.value;
    else if (op.op === "remove") Array.isArray(at) ? at.splice(Number(key), 1) : delete at?.[key];
    else if (op.op === "merge") at[key] = { ...(at[key] ?? {}), ...(op.value as object) };
    else if (op.op === "append") (at[key] ??= []).push(op.value);
  }
  return root;
}

/** A part of a JSON file (a pointer), for reading less. */
export function pointerOf(doc: Json, pointer: string) {
  let at: any = doc;
  for (const k of tokens(pointer)) {
    if (at === undefined || at === null) break;
    at = at[k];
  }
  if (at === undefined) throw new Error(`Nothing at ${pointer}.`);
  return at;
}

/* ------------------------------------------ Checks ------------------------------------------ */

const DECORATIVE = ["textbox", "shape", "image", "actionButton", "basicShape", "group", "pageNavigator", "bookmarkNavigator"];

/** Every field a JSON refers to (Column, Measure, Aggregation of a column, hierarchy level), with its table. */
function fieldsOf(v: unknown, out: { kind: "column" | "measure" | "hierarchy"; table: string; name: string; extension: boolean }[] = []) {
  if (Array.isArray(v)) v.forEach((x) => fieldsOf(x, out));
  else if (v && typeof v === "object") {
    const o = v as Json;
    for (const [kind, key] of [["column", "Column"], ["measure", "Measure"]] as const) {
      const ref = o[key]?.Expression?.SourceRef;
      if (ref?.Entity && o[key].Property) out.push({ kind, table: ref.Entity, name: o[key].Property, extension: ref.Schema === "extension" });
    }
    const h = o.HierarchyLevel?.Expression?.Hierarchy;
    const entity = h?.Expression?.SourceRef?.Entity;
    if (entity && h.Hierarchy) out.push({ kind: "hierarchy", table: entity, name: h.Hierarchy, extension: false });
    for (const x of Object.values(o)) fieldsOf(x, out);
  }
  return out;
}

export type CheckContext = { model?: ModelInfo; visualTypes: Set<string> };

/**
 * The checks of a write, on the folder as it would be: errors refuse it (nothing is written), warnings are said.
 * `changed`: the paths written or removed.
 */
export function checkFolder(after: FileContent[], changed: string[], c: CheckContext) {
  const errors: string[] = [];
  const warnings: string[] = [];
  const byPath = new Map(after.map((f) => [f.path, f]));
  for (const path of changed) {
    const f = byPath.get(path);
    if (!f || !/\.(json|pbir|platform)$/.test(path) || f.text === undefined) continue;
    try {
      parseJson(f.text, path);
    } catch (e) {
      errors.push((e as Error).message);
    }
  }
  if (errors.length) return { errors, warnings };
  const ext = byPath.get("definition/reportExtensions.json");
  const measures = new Set<string>((ext ? (parseJson(ext.text, ext.path).entities ?? []) : []).flatMap((e: Json) => (e.measures ?? []).map((m: Json) => `${e.name}|${m.name}`.toLowerCase())));
  const tables = new Map((c.model?.tables ?? []).map((t) => [t.name.toLowerCase(), t]));
  const { pages } = readStructure(after);
  const order: string[] = byPath.has("definition/pages/pages.json") ? (parseJson(byPath.get("definition/pages/pages.json")!.text, "pages.json").pageOrder ?? []) : [];
  const touched = new Set<string>();
  for (const path of changed) {
    const f = byPath.get(path);
    const page = pages.find((p) => path.startsWith(`${p.dir}/`));
    if (page) touched.add(page.dir);
    if (!f?.text || !path.endsWith(".json")) continue;
    const json = parseJson(f.text, path);
    const visual = path.match(/^definition\/pages\/([^/]+)\/visuals\/([^/]+)\/visual\.json$/);
    if (visual) {
      if (json.name !== visual[2]) errors.push(`${path}: "name" must be its folder's name, ${visual[2]}.`);
      const type = json.visual?.visualType;
      if (type && !c.visualTypes.has(type) && !DECORATIVE.includes(type)) warnings.push(`${path}: visual type "${type}" is not a known Power BI type (visual_role): check its name`);
      if (!json.position) errors.push(`${path}: a visual needs "position" (x, y, z, width, height).`);
    }
    const pageFile = path.match(/^definition\/pages\/([^/]+)\/page\.json$/);
    if (pageFile) {
      if (json.name !== pageFile[1]) errors.push(`${path}: "name" must be its folder's name, ${pageFile[1]}.`);
      if (!order.includes(pageFile[1])) warnings.push(`page ${pageFile[1]} is not in definition/pages/pages.json pageOrder: add it there`);
    }
    // Fields: the model's (when known) or the report's measures.
    for (const x of fieldsOf(path.endsWith("reportExtensions.json") ? [] : json)) {
      if (x.extension) {
        if (!measures.has(`${x.table}|${x.name}`.toLowerCase())) errors.push(`${path}: report measure '${x.table}'[${x.name}] is not in reportExtensions.json.`);
        continue;
      }
      if (!c.model) continue;
      const t = tables.get(x.table.toLowerCase());
      if (!t) {
        if (!measures.has(`${x.table}|${x.name}`.toLowerCase())) errors.push(`${path}: no table '${x.table}' in the model.`);
        continue;
      }
      const ok = x.kind === "measure" ? t.measures?.some((m) => m.name.toLowerCase() === x.name.toLowerCase()) || measures.has(`${x.table}|${x.name}`.toLowerCase()) : x.kind === "column" ? t.columns.some((col) => col.name.toLowerCase() === x.name.toLowerCase()) : true;
      if (!ok) {
        const near = [...t.columns.map((col) => col.name), ...(t.measures ?? []).map((m) => m.name)].filter((n) => n.toLowerCase().includes(x.name.toLowerCase().slice(0, 4))).slice(0, 5);
        errors.push(`${path}: no ${x.kind} [${x.name}] in table '${t.name}'${near.length ? ` (close: ${near.join(", ")})` : ""}.`);
      }
    }
  }
  for (const p of pages.filter((x) => touched.has(x.dir))) {
    const problems = layoutProblems(p.visuals.filter((v) => v.type !== "group" && !v.group).map((v) => ({ name: `${v.type}${v.title ? ` "${v.title}"` : ""} (${v.name})`, x: v.x, y: v.y, width: v.width, height: v.height, hidden: v.hidden, type: v.type, z: v.z })), p);
    if (problems.length) warnings.push(`page "${p.displayName}": ${problems.slice(0, 6).join("; ")}`);
  }
  for (const dir of order.filter((n) => !pages.some((p) => p.name === n))) if (changed.some((x) => x.includes("pages"))) errors.push(`pages.json lists page ${dir} but there is no definition/pages/${dir}/page.json.`);
  return { errors: [...new Set(errors)], warnings: [...new Set(warnings)] };
}
