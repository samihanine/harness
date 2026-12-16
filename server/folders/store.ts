/**
 * A Builder report is a PBIR folder (the `.Report` folder of a Power BI project): JSON files the AI lists, reads and
 * changes. The folder is on the user's computer (the Builder screen holds the access the user gave: the server asks
 * the browser for each file operation) or on the server (made by a Teams assistant, `.local/folders/<id>`). Both are a
 * `FolderStore`; a snapshot of the folder is kept per report and only the files changed since are read again.
 */
import { mkdir, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import { dirname, join, relative, sep } from "node:path";
import { DATA_DIR } from "../settings";
import { encode, type Part } from "../pbi/definitions";
import { ignored, isText, type FileContent, type FileEntry } from "@shared/folders";

export { ignored, isText, type FileContent, type FileEntry };

export interface FolderStore {
  list(): Promise<FileEntry[]>;
  read(paths: string[]): Promise<FileContent[]>;
  write(files: FileContent[]): Promise<void>;
  remove(paths: string[]): Promise<void>;
}

/** Where the Teams assistants' reports are made. */
export const SERVER_FOLDERS = join(DATA_DIR, "folders");

/** A path inside the folder: relative, "/" separated, never going up. */
export function safePath(path: string) {
  const p = path.replace(/\\/g, "/").replace(/^\.?\/+/, "").replace(/\/+/g, "/");
  if (!p || p.split("/").some((s) => s === ".." || s === "") || /^[a-z]:/i.test(p)) throw new Error(`Not a path inside the report's folder: "${path}".`);
  return p;
}

/** A folder of the server (a Teams assistant's report). */
export function serverStore(root: string): FolderStore {
  const full = (p: string) => join(root, ...safePath(p).split("/"));
  return {
    async list() {
      const out: FileEntry[] = [];
      const walk = async (dir: string) => {
        for (const e of await readdir(dir, { withFileTypes: true }).catch(() => [])) {
          const abs = join(dir, e.name);
          if (e.isDirectory()) await walk(abs);
          else if (e.isFile()) {
            const path = relative(root, abs).split(sep).join("/");
            if (ignored(path)) continue;
            const s = await stat(abs);
            out.push({ path, size: s.size, modified: s.mtimeMs });
          }
        }
      };
      await walk(root);
      return out;
    },
    async read(paths) {
      return Promise.all(paths.map(async (path) => {
        const data = await readFile(full(path));
        return isText(path) ? { path, text: data.toString("utf8").replace(/^﻿/, "") } : { path, base64: data.toString("base64") };
      }));
    },
    async write(files) {
      for (const f of files) {
        await mkdir(dirname(full(f.path)), { recursive: true });
        await writeFile(full(f.path), f.text !== undefined ? f.text : Buffer.from(f.base64 ?? "", "base64"));
      }
    },
    async remove(paths) {
      for (const p of paths) await rm(full(p), { force: true });
    },
  };
}

/** The user's folder, through the Builder screen (the browser holds the access: src/features/folder). */
export function browserStore(browser: (action: string, args?: Record<string, unknown>) => Promise<unknown>, report: number): FolderStore {
  return {
    list: async () => ((await browser("folder.list", { report })) as FileEntry[]).filter((f) => !ignored(f.path)),
    read: async (paths) => (await browser("folder.read", { report, paths })) as FileContent[],
    write: async (files) => void (await browser("folder.write", { report, files })),
    remove: async (paths) => void (await browser("folder.remove", { report, paths })),
  };
}

/* ------------------------------------ Snapshots ------------------------------------ */

type Kept = { size: number; modified: number; file: FileContent };
const snapshots = new Map<number, Map<string, Kept>>();

/** Every file of the folder now: only those changed since the last look are read. */
export async function snapshot(reportId: number, store: FolderStore): Promise<FileContent[]> {
  const entries = await store.list();
  const kept = snapshots.get(reportId) ?? new Map<string, Kept>();
  const changed = entries.filter((e) => {
    const k = kept.get(e.path);
    return !k || k.size !== e.size || k.modified !== e.modified;
  });
  for (let i = 0; i < changed.length; i += 200) {
    const batch = changed.slice(i, i + 200);
    const read = await store.read(batch.map((e) => e.path));
    read.forEach((file, j) => kept.set(file.path, { size: batch[j].size, modified: batch[j].modified, file }));
  }
  const present = new Set(entries.map((e) => e.path));
  for (const path of kept.keys()) if (!present.has(path)) kept.delete(path);
  snapshots.set(reportId, kept);
  return [...kept.values()].map((k) => k.file).sort((a, b) => a.path.localeCompare(b.path));
}

/** Files the server just wrote: kept as they are (their dates are read again at the next look). */
export function remember(reportId: number, files: FileContent[], removed: string[] = []) {
  const kept = snapshots.get(reportId);
  if (!kept) return;
  for (const f of files) kept.set(f.path, { size: -1, modified: -1, file: f });
  for (const p of removed) kept.delete(p);
}


/** The report's definition as Power BI parts (PBIR: definition/…, the old format: report.json; and StaticResources). */
export function partsOf(files: FileContent[]): Part[] {
  return files
    .filter((f) => f.path === "report.json" || f.path.startsWith("definition/") || f.path.startsWith("StaticResources/"))
    .map((f) => ({ path: f.path, payload: f.text !== undefined ? encode(f.text) : (f.base64 ?? ""), payloadType: "InlineBase64" }));
}
