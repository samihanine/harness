/**
 * The projects' API: the projects themselves, a folder's tree and files (read, saved, moved, removed, sent), and what
 * each kind of document needs on the screen — a trainer's report, a report folder shown in Power BI, a workbook's
 * sheets, a deck's slides, an analysis's queries. Every change made here is a version, like the assistant's.
 */
import { existsSync } from "node:fs";
import { mkdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { fileName, IMAGE_FILE, reportFolderOf, type TreeEntry } from "@shared/files";
import type { QuerySpec } from "@shared/mdx";
import { typeOf } from "@/tools/files/files";
import { checkDocument } from "@/tools/files/common";
import { row, run } from "../db";
import { queryData } from "../analysis/compute";
import { fileTables } from "../analysis/files";
import { folderFiles, folderReport, previewErrors, previewing, previewReport, pulledFiles, reportDataset, reportOfFolder, writeFolder } from "../folders/report";
import { partsOf } from "../folders/store";
import { isLegacy, legacyToPbir } from "../pbi/legacy";
import { READABLE, toMarkdown } from "../library/markdown";
import { projectDeck } from "../presenter/deck";
import { browseFolders, cleanPath, createProject, freeName, inProject, listProjects, projectRow, removeProject, resolvePath, tree, type ProjectRow } from "../projects";
import { createDocument, documentFiles, documentPath, exportDocument, type ExportFormat, type NewDocument } from "../projects/documents";
import { openInSystem, pickFolder } from "../projects/system";
import { revisions, tracked, undoRevision } from "../projects/versions";
import { readTrainer, trainerReport } from "../trainer/view";
import { reloadMessengers } from "../teams/bot";
import { loadBook, sheetView } from "../workbook/engine";

const json = (body: unknown, status = 200) => Response.json(body, { status, headers: { "Cache-Control": "no-store" } });
const bad = (m: string, status = 400) => Object.assign(new Error(m), { status });
const modifiedOf = async (abs: string) => Math.round((await stat(abs)).mtimeMs);

/** The tree as the screen shows it: a report's folder is one entry, dated by its last changed file. */
async function screenTree(p: ProjectRow, inside: string) {
  const { entries, truncated } = await tree(p, { path: inside, max: 12_000 });
  if (reportFolderOf(inside)) return { entries, truncated };
  const out: TreeEntry[] = [];
  const reports = new Map<string, TreeEntry>();
  for (const e of entries) {
    const r = reportFolderOf(e.path);
    if (!r) {
      out.push(e);
      continue;
    }
    let folder = reports.get(r.folder);
    if (!folder) reports.set(r.folder, (folder = { path: r.folder, dir: true, size: 0, modified: 0 })), out.push(folder);
    // The number of files too: one removed changes it.
    if (!e.dir) (folder.modified = Math.max(folder.modified!, e.modified ?? 0)), (folder.size = folder.size! + 1);
  }
  return { entries: out, truncated };
}

/** A file as the browser shows it. A page of the project never runs as the app's own (its scripts have no access to it). */
async function serve(p: ProjectRow, path: string, asDownload: boolean) {
  const abs = resolvePath(p, path);
  const s = await stat(abs).catch(() => undefined);
  if (!s?.isFile()) throw bad(`No file ${path}.`, 404);
  const type = typeOf(path);
  const text = /^text\/|json/.test(type) ? "; charset=utf-8" : "";
  const headers: Record<string, string> = {
    "Content-Type": /\.html?$/i.test(path) ? "text/html; charset=utf-8" : type + text,
    "Content-Disposition": `${asDownload ? "attachment" : "inline"}; filename*=UTF-8''${encodeURIComponent(fileName(path))}`,
    "Cache-Control": "no-cache",
    "X-Modified": String(Math.round(s.mtimeMs)),
    "X-Content-Type-Options": "nosniff",
    ...(type === "application/pdf" ? {} : { "Content-Security-Policy": "sandbox allow-scripts; default-src 'none'; img-src data: blob: https:; style-src 'unsafe-inline' https:; script-src 'unsafe-inline' https:; font-src data: https:; media-src data: blob:" }),
  };
  return new Response(Bun.file(abs), { headers });
}

export async function projectRoutes(req: Request, url: URL): Promise<Response | undefined> {
  const p = url.pathname;
  const m = req.method;
  if (p === "/api/projects" && m === "GET") return json(listProjects());
  if (p === "/api/projects" && m === "POST") {
    const b = (await req.json()) as { name?: string; path?: string; instructions?: string };
    return json(await createProject({ name: b.name, path: b.path || undefined, instructions: b.instructions }));
  }
  if (p === "/api/projects/pick-folder" && m === "POST") return json({ path: (await pickFolder()) ?? null });
  if (p === "/api/projects/browse" && m === "GET") return json(await browseFolders(url.searchParams.get("path") ?? undefined));
  const at = p.match(/^\/api\/projects\/(\d+)(?:\/([a-z-]+(?:\/[a-z]+)?))?$/);
  if (!at) return undefined;
  const project = projectRow(Number(at[1]));
  const what = at[2];
  if (!what) {
    if (m === "GET") return json({ ...project, missing: !existsSync(project.path) });
    if (m === "PATCH") {
      const b = (await req.json()) as Partial<Pick<ProjectRow, "name" | "instructions" | "favorites" | "excluded" | "commands" | "pinned">>;
      for (const k of ["name", "instructions", "favorites", "excluded", "commands", "pinned"] as const) if (k in b) run(`UPDATE project SET ${k} = ? WHERE id = ?`, k === "pinned" || k === "commands" ? (b[k] ? 1 : 0) : k === "name" ? String(b[k] ?? "").trim().slice(0, 120) || project.name : (b[k] ?? null), project.id);
      return json(projectRow(project.id));
    }
    if (m === "DELETE") {
      await removeProject(project.id);
      await reloadMessengers();
      return json({ ok: true });
    }
    return undefined;
  }
  if (!existsSync(project.path)) throw bad(`The project's folder is no longer there: ${project.path}`, 404);
  const path = inProject(project, url.searchParams.get("path") ?? "");
  const num = (name: string) => Number(url.searchParams.get(name)) || undefined;
  const need = () => path || (() => { throw bad("No path."); })();
  const change = <T>(label: string, paths: string[], fn: () => Promise<T>) => tracked(project, { label, paths }, fn);

  if (what === "tree" && m === "GET") return json(await screenTree(project, path));
  // Where a tab's file is: its path as the tree has it, none when it is gone.
  if (what === "where" && m === "GET") return json({ path: path && existsSync(resolvePath(project, path)) ? path : null });
  if (what === "file") {
    if (m === "GET") return serve(project, need(), url.searchParams.has("download"));
    if (m === "PUT") {
      const b = (await req.json()) as { text: string; modified?: number; quiet?: boolean };
      const abs = resolvePath(project, need());
      // Changed by someone else since it was read (the assistant, another program): never overwritten unseen.
      if (b.modified && existsSync(abs) && (await modifiedOf(abs)) !== b.modified) throw bad("The file has changed since you opened it.", 409);
      const save = async () => (await mkdir(dirname(abs), { recursive: true }), await writeFile(abs, b.text));
      // A view's state (a trainer's filters) is saved without a version each time.
      if (b.quiet) await save();
      else await change(`You edited ${path}`, [path], save);
      return json({ modified: await modifiedOf(abs), check: await checkDocument(project, path) });
    }
    if (m === "DELETE") {
      await change(`You deleted ${need()}`, [path], () => rm(resolvePath(project, path), { recursive: true, force: true }));
      return json({ ok: true });
    }
  }
  if (what === "upload" && m === "POST") {
    const form = await req.formData();
    const out: string[] = [];
    for (const f of form.getAll("file")) {
      if (!(f instanceof Blob)) continue;
      if (f.size > 200 * 1024 * 1024) throw bad("File larger than 200 MB", 413);
      const target = await freeName(project, [path, ((f as File).name ?? "file").replace(/[\\/:*?"<>|]/g, "_")].filter(Boolean).join("/"));
      const data = new Uint8Array(await f.arrayBuffer());
      await change(`You added ${target}`, [target], async () => (await mkdir(dirname(resolvePath(project, target)), { recursive: true }), await writeFile(resolvePath(project, target), data)));
      out.push(target);
    }
    return json({ paths: out });
  }
  if (what === "folder" && m === "POST") {
    const target = await freeName(project, need());
    await mkdir(resolvePath(project, target), { recursive: true });
    return json({ path: target });
  }
  if (what === "move" && m === "POST") {
    const b = (await req.json()) as { from: string; to: string };
    const from = cleanPath(b.from), to = cleanPath(b.to);
    const [src, dst] = [resolvePath(project, from), resolvePath(project, to)];
    if (!from || !to || !existsSync(src)) throw bad(`No file ${from}.`, 404);
    if (existsSync(dst) && src.toLowerCase() !== dst.toLowerCase()) throw bad(`${to} exists already.`, 409);
    await change(`You renamed ${from}`, [from, to], async () => (await mkdir(dirname(dst), { recursive: true }), await rename(src, dst)));
    return json({ path: to });
  }
  if (what === "new" && m === "POST") {
    const d = (await req.json()) as NewDocument;
    const target = await documentPath(project, d);
    await change(`You made ${target}`, documentFiles(d, target), () => createDocument(project, d, target));
    return json({ path: target });
  }
  if (what === "open" && m === "POST") {
    const abs = resolvePath(project, need() === "." ? "" : path);
    if (!existsSync(abs)) throw bad(`No file ${path}.`, 404);
    return (openInSystem(abs), json({ ok: true }));
  }
  if (what === "versions" && m === "GET") return json(revisions(project.id, 100));
  if (what === "undo" && m === "POST") return json(await undoRevision(project, (await req.json()) as { revision?: number }));
  if (what === "export" && m === "GET") {
    const e = await exportDocument(project, need(), (url.searchParams.get("format") ?? undefined) as ExportFormat | undefined, url.searchParams.get("views") === "pictures" ? "pictures" : "live");
    return new Response(e.data as unknown as BodyInit, { headers: { "Content-Type": e.type, "Content-Disposition": `attachment; filename*=UTF-8''${encodeURIComponent(e.name)}`, "Cache-Control": "no-store", ...(e.warnings.length && { "X-Warnings": encodeURIComponent(e.warnings.join("; ")) }) } });
  }
  // A Word, PowerPoint, old Excel… file as markdown (to look at).
  if (what === "markdown" && m === "GET") {
    if (!READABLE.test(need())) throw bad("This file cannot be shown.", 415);
    return new Response(await toMarkdown(path, new Uint8Array(await readFile(resolvePath(project, path)))), { headers: { "Content-Type": "text/markdown; charset=utf-8", "Cache-Control": "no-store" } });
  }
  if (what === "sheet" && m === "GET") return json(sheetView(await loadBook(resolvePath(project, need())), url.searchParams.get("sheet") ?? undefined, { row: num("row"), column: num("column") }));
  if (what === "table" && m === "GET") {
    const t = await fileTables(project, [need()]);
    const at = Math.max(0, Math.floor(num("at") ?? 0));
    return json({ columns: t.tables[0].columns, rows: t.db.query("SELECT * FROM data LIMIT 1000 OFFSET ?").values(at), at, total: t.tables[0].rows });
  }
  if (what === "deck" && m === "GET") return json(await projectDeck(project, need()));
  if (what === "query" && m === "POST") {
    const b = (await req.json()) as { query: QuerySpec; fresh?: boolean };
    return json(await queryData(project, b.query, !!b.fresh));
  }
  if (what === "trainer" && m === "GET") {
    const file = await readTrainer(project, need());
    return json({ file, report: await trainerReport(file), modified: await modifiedOf(resolvePath(project, path)) });
  }
  // A report folder: its row (its copy in Power BI, its model), shown again when its files changed, saved from the editor.
  if (what.startsWith("report")) {
    const abs = resolvePath(project, need());
    if (!/\.Report$/i.test(path) || !existsSync(abs)) throw bad(`No report folder ${path}.`, 404);
    const r = reportOfFolder(abs);
    if (what === "report" && m === "GET") {
      const files = await folderFiles(r);
      const dataset = await reportDataset(r, files).then((d) => ({ id: d.id, name: d.name }), (e) => ({ error: e instanceof Error ? e.message : String(e) }));
      return json({ report: folderReport(r.id), dataset, legacy: isLegacy(partsOf(files)), previewing: previewing(r.id), error: previewErrors.get(r.id) });
    }
    if (what === "report/files" && m === "GET") return json(await folderFiles(r));
    if (what === "report/status" && m === "GET") return json({ previewing: previewing(r.id), error: previewErrors.get(r.id) });
    if (what === "report/preview" && m === "POST") return json({ ...(await previewReport(r.id, await folderFiles(r))), report: folderReport(r.id) });
    if (what === "report/pull" && m === "POST") {
      const out = await pulledFiles(r.id, await folderFiles(r));
      await change(`You edited ${path} in Power BI`, [...out.files.map((f) => f.path), ...out.removed].map((f) => `${path}/${f}`), () => writeFolder(r, out.files, out.removed));
      return json({ changed: out.files.length + out.removed.length });
    }
    if (what === "report/model" && m === "POST") {
      const id = ((await req.json()) as { datasetId: number }).datasetId;
      if (!row("SELECT 1 FROM dataset WHERE id = ? AND (public = 1 OR owner_id = ?)", id, project.owner_id)) throw bad("No such semantic model.", 404);
      run("UPDATE report SET dataset_id = ? WHERE id = ?", id, r.id);
      return json({ ok: true });
    }
    // The old format (one report.json) as PBIR files: what the assistant works on.
    if (what === "report/convert" && m === "POST") {
      const parts = partsOf(await folderFiles(r));
      if (!isLegacy(parts)) throw bad("The folder is already in the PBIR format");
      const files = legacyToPbir(parts).parts.filter((x) => x.path.startsWith("definition/")).map((x) => ({ path: x.path, text: Buffer.from(x.payload, "base64").toString("utf8") }));
      await change(`Converted ${path} to PBIR`, [path], () => writeFolder(r, files, ["report.json"]));
      return json({ ok: true });
    }
  }
  return undefined;
}

/** The pictures a deck shows from its project (`project:<id>/<path>` sources), and nothing else of it. */
export async function projectPictureRoute(url: URL): Promise<Response> {
  const m = url.pathname.match(/^\/api\/project-pictures\/(\d+)\/(.+)$/);
  const path = m && decodeURIComponent(m[2]);
  if (!m || !path || !IMAGE_FILE.test(path)) throw bad("No such picture.", 404);
  return serve(projectRow(Number(m[1])), path, false);
}
