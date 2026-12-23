/**
 * The Builder's tools: a Power BI report is a `.Report` folder of the project (PBIR files). The AI starts from the
 * outline, reads only the files (or the part of a file) it needs, writes whole files or JSON patches (checked before
 * anything is written: JSON, fields against the model, names, places), adds visuals from a short description, and looks
 * at the result as Power BI draws it. Each write is a version (undo_changes). After a write the report is shown again
 * in Power BI in the background (the screen reloads).
 */
import { z } from "zod";
import { existsSync } from "node:fs";
import { reportFolderOf } from "@shared/files";
import { reportModel } from "@server/elements/report";
import { applyPatch, checkFolder, outline, parseJson, pointerOf, readStructure, type PatchOp } from "@server/folders/outline";
import { folderFiles, previewErrors, previewReport, reportDataset, reportOfFolder, writeFolder, type FolderReport } from "@server/folders/report";
import type { FileContent } from "@server/folders/store";
import { safePath } from "@server/folders/store";
import { buildPage, buildVisual, newName, type VisualSpec } from "@server/pbi/visual-spec";
import { inProject, resolvePath } from "@server/projects";
import { changing, visualTypes } from "../files/common";
import { reportPicture } from "../powerbi/screenshot";
import { viewFilter } from "../powerbi/view-filter";
import { base64, tool, type ToolContext } from "../tool";

/* ------------------------------------------ Helpers ------------------------------------------ */

const report = z.string().describe("The report's folder in the project, e.g. \"Sales.Report\".");
type Folder = FolderReport & { path: string };

/** A report folder of the project (its row: the ids of its preview, its model). */
export async function folderAt(ctx: ToolContext, given: string): Promise<{ r: Folder; files: FileContent[] }> {
  const path = reportFolderOf(inProject(ctx.project, given))?.folder;
  if (!path) throw new Error(`${given} is not a .Report folder (list_files shows them; create_document type builder makes one).`);
  const abs = resolvePath(ctx.project, path);
  if (!existsSync(abs)) throw new Error(`No report folder ${path}.`);
  let r = reportOfFolder(abs);
  const files = await folderFiles(r);
  // The model its definition.pbir names (its fields are checked against it).
  await reportDataset(r, files).catch(() => undefined);
  r = reportOfFolder(abs);
  return { r: { ...r, path }, files };
}

/** The report shown again in Power BI from its files, in the background (the screen reloads when it is done). */
function previewLater(ctx: ToolContext, r: Folder, files: FileContent[]) {
  void previewReport(r.id, files)
    .then((x) => x.imported && ctx.effect("reload", { path: r.path }))
    .catch((e) => ctx.effect("report_error", { path: r.path, error: e instanceof Error ? e.message : String(e) }));
}

/** Writes files (and removals) to the report's folder once the folder as it would be passes the checks. Returns what to say. */
async function commit(ctx: ToolContext, r: Folder, current: FileContent[], files: FileContent[], removed: string[]) {
  const byPath = new Map(current.map((f) => [f.path, f]));
  const after = new Map(byPath);
  for (const p of removed) after.delete(p);
  for (const f of files) after.set(f.path, f);
  const changed = [...files.map((f) => f.path), ...removed];
  const { errors, warnings } = checkFolder([...after.values()], changed, { model: reportModel(r.dataset_id), visualTypes: visualTypes() });
  if (errors.length) throw new Error(`Nothing was written: ${errors.slice(0, 12).join(" | ")}${errors.length > 12 ? ` (+${errors.length - 12})` : ""}`);
  await changing(ctx, `Edit ${r.path}`, changed.map((p) => `${r.path}/${p}`), () => writeFolder(r, files, removed.filter((p) => byPath.has(p))));
  previewLater(ctx, r, [...after.values()]);
  const failed = previewErrors.get(r.id);
  return `${warnings.length ? `\nWarnings: ${warnings.join(" | ")}` : ""}${failed ? `\nThe previous preview failed: ${failed}` : ""}\nThe report is being shown again in Power BI (preview_report waits for it).`;
}

const fileArg = z.object({
  path: z.string().describe("Path inside the .Report folder, e.g. definition/pages/<page>/visuals/<visual>/visual.json"),
  json: z.any().optional().describe("The whole JSON content of the file."),
  text: z.string().optional().describe("The whole content as text (non-JSON files)."),
  patch: z.array(z.object({ op: z.enum(["set", "remove", "merge", "append"]), pointer: z.string().describe("JSON pointer, e.g. /position/x or /visual/objects/legend/0/properties/show"), value: z.any().optional() })).optional().describe("Changes to the file's JSON: set a value, remove it, merge an object into it, append to an array (parents are made)."),
  delete: z.boolean().optional().describe("Remove the file (a page or a visual: remove its folder's files, given as the folder path ending with /)."),
});

/* -------------------------------------------- Tools -------------------------------------------- */

export const reportOutline = tool({
  name: "report_outline",
  description:
    "The report folder in short: its pages (file, size), each visual (type, title, name, x,y width×height, z, fields by role), the report measures and the other files. Start here; then read only the files you need.",
  args: z.object({ report, page: z.string().optional().describe("One page only (name or display name).") }),
  async run(a, ctx) {
    const { r, files } = await folderAt(ctx, a.report);
    return outline(files, { page: a.page, name: r.name });
  },
});

/** The files a path names: a path, a folder (ending with /), or a pattern (* within a name, ** across folders). */
export function matchPaths(files: FileContent[], pattern: string): string[] {
  const p = pattern.replace(/\\/g, "/").replace(/^\.?\//, "");
  if (p === "" || p.endsWith("/")) return files.filter((f) => f.path.startsWith(p)).map((f) => f.path);
  if (!p.includes("*")) return files.some((f) => f.path === p) ? [p] : [];
  const re = new RegExp(`^${p.split("**").map((part) => part.split("*").map((x) => x.replace(/[.+?^${}()|[\]\\]/g, "\\$&")).join("[^/]*")).join(".*")}$`);
  return files.filter((f) => re.test(f.path)).map((f) => f.path);
}

const MAX_READ = 28_000;

export const readReportFiles = tool({
  name: "read_report_files",
  description:
    "Read files of the report folder in ONE call: paths, folders (ending with /: lists their files) or patterns (* within a name, ** across folders), e.g. [\"definition/pages/*/visuals/*/visual.json\"] with pointer \"/position\" gives every visual's place, one line each; [\"definition/bookmarks/*.bookmark.json\"] with pointer \"/explorationState/sections\". `pointer` (JSON pointer) keeps one part of each file (files without it are skipped). Whole files come minified. Ask for everything you need at once, never file by file.",
  args: z.object({ report, paths: z.array(z.string()).min(1).max(30), pointer: z.string().optional() }),
  async run(a, ctx) {
    const { files } = await folderAt(ctx, a.report);
    const byPath = new Map(files.map((f) => [f.path, f]));
    const out: string[] = [];
    const left: string[] = [];
    const missing: string[] = [];
    let size = 0;
    const seen = new Set<string>();
    const push = (text: string, path: string) => {
      if (size + text.length > MAX_READ) return void left.push(path);
      size += text.length;
      out.push(text);
    };
    for (const raw of a.paths) {
      const listing = raw.endsWith("/") || raw === "";
      const paths = matchPaths(files, raw);
      if (!paths.length) {
        missing.push(raw);
        continue;
      }
      if (listing) {
        push(`${raw || "/"}: ${paths.join(", ")}`, raw);
        continue;
      }
      for (const path of paths) {
        if (seen.has(path)) continue;
        seen.add(path);
        const f = byPath.get(path)!;
        if (f.text === undefined) {
          push(`${path}: a binary file (${Math.round(((f.base64?.length ?? 0) * 3) / 4 / 1024)} KB)`, path);
          continue;
        }
        if (!/\.(json|pbir|platform)$/.test(path)) {
          push(`${path}:\n${f.text}`, path);
          continue;
        }
        let value: unknown;
        try {
          value = parseJson(f.text, path);
          if (a.pointer) value = pointerOf(value as Record<string, unknown>, a.pointer);
        } catch {
          if (a.pointer) continue; // this file has nothing there
          push(`${path}:\n${f.text}`, path);
          continue;
        }
        push(`${path}: ${JSON.stringify(value)}`, path);
      }
    }
    if (missing.length) out.push(`Nothing at: ${missing.join(", ")}.`);
    if (left.length) out.push(`Not shown (this answer is full, ${MAX_READ} characters): ${left.length} file(s), from ${left[0]}. Read them in another call, or a smaller part with pointer.`);
    return out.join("\n") || "Nothing.";
  },
});

export const writeReportFiles = tool({
  name: "write_report_files",
  description:
    "Change the report folder's files in one go (all checked first: JSON, fields against the model and the report measures, page and visual names = their folder names, pages listed in pages.json, places on the page; a refused write changes nothing). Per file: `json` (the whole content), `text`, `patch` (JSON pointer changes: the cheapest for a few values; with a pattern path such as definition/pages/<page>/visuals/*/visual.json the same patch goes to every matching file), or `delete`. Put every change of a step in ONE call. New page: definition/pages/<name>/page.json and its name added to pages.json pageOrder. New visual: definition/pages/<page>/visuals/<name>/visual.json (names: 20 hex characters, unique). Then preview_report.",
  args: z.object({ report, files: z.array(fileArg).min(1).max(40) }),
  changes: true,
  async run(a, ctx) {
    const { r, files: current } = await folderAt(ctx, a.report);
    const byPath = new Map(current.map((f) => [f.path, f]));
    const written: FileContent[] = [];
    const removed: string[] = [];
    for (const f of a.files) {
      const isDir = f.path.endsWith("/");
      const path = isDir ? safePath(f.path.slice(0, -1)) + "/" : f.path.includes("*") ? f.path : safePath(f.path);
      if (f.delete) {
        const gone = isDir ? current.filter((x) => x.path.startsWith(path)).map((x) => x.path) : [path];
        if (!gone.some((p) => byPath.has(p))) throw new Error(`Nothing to remove at ${f.path}.`);
        removed.push(...gone);
        continue;
      }
      if (isDir) throw new Error(`${f.path}: a file path, not a folder.`);
      if (f.patch && f.path.includes("*")) {
        // the same changes to every file the pattern names (e.g. hide the title of every visual of a page)
        const paths = matchPaths(current, f.path);
        if (!paths.length) throw new Error(`${f.path}: no file matches.`);
        for (const p of paths) {
          const was = written.find((x) => x.path === p) ?? byPath.get(p)!;
          if (was.text === undefined) continue;
          const doc = applyPatch(parseJson(was.text, p), f.patch as PatchOp[], p);
          const i = written.findIndex((x) => x.path === p);
          if (i >= 0) written.splice(i, 1);
          written.push({ path: p, text: JSON.stringify(doc, null, 2) });
        }
        continue;
      }
      if (f.patch) {
        const was = written.find((x) => x.path === path) ?? byPath.get(path);
        if (!was?.text && was?.text !== "") throw new Error(`${path}: no such file to patch (write it whole with json).`);
        const doc = applyPatch(parseJson(was.text, path), f.patch as PatchOp[], path);
        const i = written.findIndex((x) => x.path === path);
        if (i >= 0) written.splice(i, 1);
        written.push({ path, text: JSON.stringify(doc, null, 2) });
      } else if (f.json !== undefined) written.push({ path, text: JSON.stringify(typeof f.json === "string" ? parseJson(f.json, path) : f.json, null, 2) });
      else if (f.text !== undefined) written.push({ path, text: f.text });
      else throw new Error(`${path}: give json, text, patch or delete.`);
    }
    const files = [...new Map(written.map((f) => [f.path, f])).values()];
    const said = await commit(ctx, r, current, files, removed);
    return `Written: ${files.map((f) => f.path).join(", ") || "-"}${removed.length ? `; removed: ${removed.join(", ")}` : ""}.${said}`;
  },
});

const visualSpec = z.object({
  type: z.string().describe("Power BI visual type: cardVisual, card, tableEx, pivotTable, clusteredColumnChart, clusteredBarChart, lineChart, areaChart, donutChart, slicer, textbox, shape, image, actionButton…"),
  x: z.number(), y: z.number(), width: z.number(), height: z.number(),
  fields: z.record(z.string(), z.array(z.string())).optional().describe("Fields by role (visual_role), e.g. {\"Category\": [\"'Date'[Month]\"], \"Y\": [\"[Sales]\"]}; a column summed: Sum('T'[C])."),
  title: z.string().optional(),
  sort: z.object({ field: z.string(), descending: z.boolean().optional() }).optional(),
  text: z.string().optional().describe("textbox: its text (one paragraph per line); actionButton: its label."),
  top: z.object({ count: z.number(), by: z.string(), bottom: z.boolean().optional() }).optional(),
  textStyle: z.object({ fontSize: z.number().optional(), bold: z.boolean().optional(), italic: z.boolean().optional(), color: z.string().optional(), fontFamily: z.string().optional(), align: z.enum(["left", "center", "right"]).optional() }).optional(),
  imageUrl: z.string().optional(),
  icon: z.string().optional(),
  action: z.object({ type: z.enum(["page", "bookmark", "back", "url"]), target: z.string().optional() }).optional(),
  shape: z.string().optional(),
  fill: z.string().optional(),
});

export const addReportVisuals = tool({
  name: "add_report_visuals",
  description:
    "Add visuals to a page from a short description (the visual.json files are written for you: fields resolved against the model, as Power BI writes them), optionally on a new page. Cheaper than writing visual.json whole; fine-tune them afterwards with write_report_files patches (formats in visual.objects / visual.visualContainerObjects).",
  args: z.object({
    report,
    page: z.string().optional().describe("The page (name or display name)."),
    new_page: z.object({ display_name: z.string(), width: z.number().optional(), height: z.number().optional() }).optional().describe("Make a new page (last) and add the visuals to it."),
    visuals: z.array(visualSpec).max(30).default([]),
  }),
  changes: true,
  async run(a, ctx) {
    const { r, files: current } = await folderAt(ctx, a.report);
    const { pages, measures } = readStructure(current);
    const files: FileContent[] = [];
    const schemaOf = (suffix: string) => {
      const any = current.find((f) => f.path.endsWith(suffix) && f.text);
      return any ? (parseJson(any.text, any.path).$schema as string | undefined) : undefined;
    };
    let dir: string;
    let size = { width: 1280, height: 720 };
    if (a.new_page) {
      const name = newName();
      dir = `definition/pages/${name}`;
      size = { width: a.new_page.width ?? 1280, height: a.new_page.height ?? 720 };
      files.push({ path: `${dir}/page.json`, text: JSON.stringify(buildPage(name, a.new_page.display_name, size.width, size.height, schemaOf("/page.json")), null, 2) });
      const meta = current.find((f) => f.path === "definition/pages/pages.json");
      const pj = meta ? parseJson(meta.text, meta.path) : { pageOrder: [] };
      pj.pageOrder = [...(pj.pageOrder ?? []), name];
      pj.activePageName ??= name;
      files.push({ path: "definition/pages/pages.json", text: JSON.stringify(pj, null, 2) });
    } else {
      const p = a.page ? pages.find((x) => [x.name, x.displayName].some((n) => n.toLowerCase() === a.page!.toLowerCase())) : pages.length === 1 ? pages[0] : undefined;
      if (!p) throw new Error(a.page ? `No page "${a.page}". Pages: ${pages.map((x) => `"${x.displayName}" (${x.name})`).join(", ")}.` : "Give page (or new_page).");
      dir = p.dir;
      size = p;
    }
    const info = reportModel(r.dataset_id);
    const ext = measures.map((m: { table: string; name: string }) => ({ table: m.table, name: m.name }));
    let z = Math.max(0, ...(pages.find((p) => p.dir === dir)?.visuals.map((v) => v.z) ?? [0]));
    const made: string[] = [];
    const errors: string[] = [];
    for (const [i, spec] of a.visuals.entries()) {
      try {
        const name = newName();
        z += 1000;
        files.push({ path: `${dir}/visuals/${name}/visual.json`, text: JSON.stringify(buildVisual(spec as VisualSpec, name, z, info, ext, schemaOf("/visual.json")), null, 2) });
        made.push(`${spec.type}${spec.title ? ` "${spec.title}"` : ""} = ${name}`);
      } catch (e) {
        errors.push(`visual ${i + 1} (${spec.type}): ${e instanceof Error ? e.message : e}`);
      }
    }
    if (errors.length) throw new Error(`Nothing was written: ${errors.join(" | ")}`);
    const said = await commit(ctx, r, current, files, []);
    return `${a.new_page ? `New page "${a.new_page.display_name}" (${dir}, ${size.width}×${size.height}). ` : ""}Added: ${made.join(", ") || "no visual"}.${said}`;
  },
});

export const previewReportTool = tool({
  name: "preview_report",
  description:
    "See the report as Power BI draws it now (its folder's files are shown in Power BI first when they changed): a page (name or display name; default the first) or one visual, with filters. Says which visuals are not drawn (a wrong field or role, too heavy) and Power BI's errors.",
  args: z.object({ report, page: z.string().optional(), visual: z.string().optional(), filters: z.array(viewFilter).optional() }),
  async run(a, ctx) {
    const { shot } = await reportPicture(ctx, a);
    const stuck = shot.notDrawn.length ? `\nNOT DRAWN: ${shot.notDrawn.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ")} — fix its visual.json (fields, roles, a heavy measure) rather than looking again.` : "";
    const errors = shot.errors.length ? `\nVisual errors: ${shot.errors.join(" | ")}` : "";
    return {
      text: `Page "${shot.page.displayName}" (${shot.page.name})${a.visual ? `, visual ${a.visual}` : ""}. Drawn: ${shot.visuals.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ") || "nothing"}.${stuck}${errors}`,
      images: [{ mediaType: "image/png", data: base64(shot.png) }],
    };
  },
});

export const FOLDER_TOOLS = [reportOutline, readReportFiles, writeReportFiles, addReportVisuals, previewReportTool];
