/**
 * The user's report folders, from the Builder screen: the browser holds the access (File System Access API, Edge and
 * Chrome), kept in IndexedDB per report so it survives a reload (the browser then asks again with a click when it
 * forgot the permission). The server reads and writes the folder through the screen's actions (folder.list / read /
 * write / remove); the screen sends the files for the preview.
 */
import { ignored, isText, type FileContent, type FileEntry } from "@shared/folders";

type Permission = "granted" | "prompt" | "denied";
export type Dir = FileSystemDirectoryHandle & {
  queryPermission(o: { mode: "readwrite" }): Promise<Permission>;
  requestPermission(o: { mode: "readwrite" }): Promise<Permission>;
  entries(): AsyncIterable<[string, FileSystemHandle]>;
};

export const foldersSupported = () => typeof window !== "undefined" && "showDirectoryPicker" in window;

/* ------------------------------------- Kept handles ------------------------------------- */

const DB = "assistant-folders";
function idb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const open = indexedDB.open(DB, 1);
    open.onupgradeneeded = () => open.result.createObjectStore("handles");
    open.onsuccess = () => resolve(open.result);
    open.onerror = () => reject(open.error);
  });
}
async function idbDo<T>(mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest): Promise<T> {
  const db = await idb();
  return new Promise((resolve, reject) => {
    const r = fn(db.transaction("handles", mode).objectStore("handles"));
    r.onsuccess = () => resolve(r.result as T);
    r.onerror = () => reject(r.error);
  });
}

/** Kept by a report's id (Builder), or by a key such as "computer:<name>" (the general chat's folders). */
export const keepHandle = (key: number | string, dir: FileSystemDirectoryHandle) => idbDo<void>("readwrite", (s) => s.put(dir, key));
export const handleOf = (key: number | string) => idbDo<Dir | undefined>("readonly", (s) => s.get(key));
export const forgetHandle = (key: number | string) => idbDo<void>("readwrite", (s) => s.delete(key));

/** The access to a report's folder now: granted, to ask again (a click), or none (the folder was never opened here). */
export async function access(reportId: number): Promise<Permission | "none"> {
  const dir = await handleOf(reportId).catch(() => undefined);
  if (!dir) return "none";
  return dir.queryPermission({ mode: "readwrite" });
}

/** Asks the browser for the access again (needs the user's click). */
export async function askAccess(reportId: number) {
  const dir = await handleOf(reportId);
  return dir ? (await dir.requestPermission({ mode: "readwrite" })) === "granted" : false;
}

/** The report's folder, its access checked (the AI's actions run without a click: they cannot ask for it). */
async function folder(reportId: number): Promise<Dir> {
  const dir = await handleOf(reportId);
  if (!dir) throw new Error("This browser has not opened the report's folder: the user opens it again from the Builder (Open a .Report folder).");
  if ((await dir.queryPermission({ mode: "readwrite" })) !== "granted") throw new Error("The browser needs the user's permission to the report's folder again: they click \"Allow access\" on the Builder, then ask you again.");
  return dir;
}

/* ------------------------------------- Picking ------------------------------------- */

/**
 * A folder chosen by the user: a `.Report` folder itself, or a folder holding one (a Power BI project). `parent` is
 * the chosen folder (where a new report's .pbip and .Report go).
 */
export async function pickFolder(): Promise<{ parent: Dir; report?: Dir; reports: string[] }> {
  const parent = (await (window as unknown as { showDirectoryPicker(o: object): Promise<Dir> }).showDirectoryPicker({ mode: "readwrite", id: "assistant-report" })) as Dir;
  if (/\.Report$/i.test(parent.name)) return { parent, report: parent, reports: [parent.name] };
  const reports: string[] = [];
  for await (const [name, h] of parent.entries()) if (h.kind === "directory" && /\.Report$/i.test(name)) reports.push(name);
  return { parent, report: reports.length === 1 ? ((await parent.getDirectoryHandle(reports[0])) as Dir) : undefined, reports };
}

export const subfolder = async (parent: Dir, name: string) => (await parent.getDirectoryHandle(name, { create: true })) as Dir;

/* ---------------------------------- Files ---------------------------------- */

async function walk(dir: Dir, prefix = "", out: { path: string; file: FileSystemFileHandle }[] = []) {
  for await (const [name, h] of dir.entries()) {
    const path = prefix ? `${prefix}/${name}` : name;
    if (ignored(path) || ignored(`${path}/`)) continue;
    if (h.kind === "directory") await walk(h as Dir, path, out);
    else out.push({ path, file: h as FileSystemFileHandle });
  }
  return out;
}

async function fileAt(dir: Dir, path: string, create = false): Promise<FileSystemFileHandle> {
  const parts = path.split("/").filter(Boolean);
  if (parts.some((p) => p === "..")) throw new Error(`Not a path inside the folder: ${path}`);
  let at: FileSystemDirectoryHandle = dir;
  for (const p of parts.slice(0, -1)) at = await at.getDirectoryHandle(p, { create });
  return at.getFileHandle(parts[parts.length - 1], { create });
}

export const toBase64 = async (blob: Blob) => {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
};
export const fromBase64 = (b64: string) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));

/** Contents read before, kept while the file's date and size stay (the preview sends every file). */
const cache = new Map<string, { size: number; modified: number; content: FileContent }>();

export async function listFiles(dir: Dir): Promise<FileEntry[]> {
  const files = await walk(dir);
  return Promise.all(files.map(async ({ path, file }) => {
    const f = await file.getFile();
    return { path, size: f.size, modified: f.lastModified };
  }));
}

export async function readFiles(dir: Dir, paths: string[], key = dir.name): Promise<FileContent[]> {
  return Promise.all(paths.map(async (path) => {
    const f = await (await fileAt(dir, path)).getFile();
    const kept = cache.get(`${key}|${path}`);
    if (kept && kept.size === f.size && kept.modified === f.lastModified) return kept.content;
    const content: FileContent = isText(path) ? { path, text: (await f.text()).replace(/^﻿/, "") } : { path, base64: await toBase64(f) };
    cache.set(`${key}|${path}`, { size: f.size, modified: f.lastModified, content });
    return content;
  }));
}

export async function writeFiles(dir: Dir, files: FileContent[]) {
  for (const f of files) {
    const w = await (await fileAt(dir, f.path, true)).createWritable();
    await w.write(f.text !== undefined ? f.text : (fromBase64(f.base64 ?? "") as unknown as BufferSource));
    await w.close();
  }
}

/** Removes files, then the folders they leave empty (a page's or a visual's folder). */
export async function removeFiles(dir: Dir, paths: string[]) {
  for (const path of paths) {
    const parts = path.split("/").filter(Boolean);
    const chain: FileSystemDirectoryHandle[] = [dir];
    try {
      for (const p of parts.slice(0, -1)) chain.push(await chain[chain.length - 1].getDirectoryHandle(p));
      await chain[chain.length - 1].removeEntry(parts[parts.length - 1]);
    } catch {
      continue; // already gone
    }
    for (let i = chain.length - 1; i > 0; i--) {
      const it = (chain[i] as Dir).entries()[Symbol.asyncIterator]();
      if (!(await it.next()).done) break;
      await chain[i - 1].removeEntry(parts[i - 1]).catch(() => undefined);
    }
  }
}

/** Every file of the folder (the preview, the download). */
export async function allFiles(reportId: number): Promise<FileContent[]> {
  const dir = await folder(reportId);
  return readFiles(dir, (await listFiles(dir)).map((f) => f.path), String(reportId));
}

/** A short signature of the folder (paths, sizes, dates): it changed when this changes. */
export async function folderSignature(reportId: number) {
  const dir = await folder(reportId);
  return (await listFiles(dir)).map((f) => `${f.path}:${f.size}:${f.modified}`).sort().join("|");
}

/** The actions the server calls on the report's folder (src/tools/folder through server/folders/store.ts). */
export function folderActions(onWrite?: (reportId: number) => void) {
  return {
    "folder.list": async (a: { report: number }) => listFiles(await folder(a.report)),
    "folder.read": async (a: { report: number; paths: string[] }) => readFiles(await folder(a.report), a.paths, String(a.report)),
    "folder.write": async (a: { report: number; files: FileContent[] }) => (await writeFiles(await folder(a.report), a.files), onWrite?.(a.report), { ok: true }),
    "folder.remove": async (a: { report: number; paths: string[] }) => (await removeFiles(await folder(a.report), a.paths), onWrite?.(a.report), { ok: true }),
  } as Record<string, (args: any) => Promise<unknown>>;
}

/** Writes and removals the server sent (a save in Power BI's editor, a conversion). */
export async function applyToFolder(reportId: number, change: { files: FileContent[]; removed: string[] }) {
  const dir = await folder(reportId);
  await writeFiles(dir, change.files);
  await removeFiles(dir, change.removed);
}

/** Writes a new report's folder (and its .pbip next to it) in the chosen folder. */
export async function writeNewReport(parent: Dir, made: { folder: string; files: FileContent[]; pbip?: FileContent }) {
  const dir = await subfolder(parent, made.folder);
  await writeFiles(dir, made.files);
  if (made.pbip) await writeFiles(parent, [made.pbip]);
  return dir;
}
