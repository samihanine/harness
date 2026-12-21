/**
 * The general chat's folders: any folder of the user's computer they open (File System Access API, Edge and Chrome),
 * kept in IndexedDB by name ("computer:<name>") so they come back after a reload — the browser then asks for the
 * permission again with a click. The server lists, reads and writes their files through the screen's actions
 * (computer.list / read / write: src/tools/chat/files.ts); the viewer reads them directly.
 */
import { TEXT_FILE, type ComputerFolder } from "@shared/tabs";
import { readLocal, useLocal, writeLocal } from "@/lib/store";
import { forgetHandle, fromBase64, handleOf, keepHandle, toBase64, type Dir } from "./index";

const KEY = "computer-folders";
const handleKey = (name: string) => `computer:${name}`;
/** Never listed: tools' and systems' own folders. */
const SKIP = /^(node_modules|\.git|\.venv|__pycache__|\.pbi|\$RECYCLE\.BIN|System Volume Information)$/i;

export const useComputerFolders = () => useLocal<string[]>(KEY, []);

/** Asks the user for a folder (read and write) and keeps it: its name in the chat. */
export async function addComputerFolder(): Promise<string> {
  const dir = (await (window as unknown as { showDirectoryPicker(o: object): Promise<Dir> }).showDirectoryPicker({ mode: "readwrite", id: "assistant-chat" })) as Dir;
  const names = readLocal<string[]>(KEY, []);
  // Another folder of the same name: a number after it.
  let name = dir.name;
  for (let n = 2; names.includes(name) && !(await handleOf(handleKey(name)).then((h) => h && h.isSameEntry(dir))); n++) name = `${dir.name} (${n})`;
  await keepHandle(handleKey(name), dir);
  if (!names.includes(name)) writeLocal(KEY, [...names, name]);
  return name;
}

export async function removeComputerFolder(name: string) {
  await forgetHandle(handleKey(name)).catch(() => undefined);
  writeLocal(KEY, readLocal<string[]>(KEY, []).filter((n) => n !== name));
}

/** Each folder and whether the browser may use it now (sent with every message). */
export async function computerFolders(): Promise<ComputerFolder[]> {
  return Promise.all(readLocal<string[]>(KEY, []).map(async (name) => {
    const dir = await handleOf(handleKey(name)).catch(() => undefined);
    return { name, access: dir ? await dir.queryPermission({ mode: "readwrite" }) : "none" } as ComputerFolder;
  }));
}

/** Asks the permission again (needs the user's click). */
export async function allowComputerFolder(name: string) {
  const dir = await handleOf(handleKey(name));
  return dir ? (await dir.requestPermission({ mode: "readwrite" })) === "granted" : false;
}

async function folder(name: string): Promise<Dir> {
  const dir = await handleOf(handleKey(name));
  if (!dir) throw new Error(`The folder "${name}" is not open in this browser any more: the user adds it again (Folders).`);
  if ((await dir.queryPermission({ mode: "readwrite" })) !== "granted") throw new Error(`The browser needs the user's permission to "${name}" again: they click Allow in Folders, then ask again.`);
  return dir;
}

const parts = (path: string) => {
  const p = path.split("/").filter(Boolean);
  if (p.some((x) => x === "..")) throw new Error(`Not a path inside the folder: ${path}`);
  return p;
};
async function dirAt(root: Dir, path: string, create = false): Promise<Dir> {
  let at = root;
  for (const p of parts(path)) at = (await at.getDirectoryHandle(p, { create })) as Dir;
  return at;
}
async function fileAt(root: Dir, path: string, create = false) {
  const p = parts(path);
  if (!p.length) throw new Error("A file's path is needed.");
  return (await dirAt(root, p.slice(0, -1).join("/"), create)).getFileHandle(p[p.length - 1], { create });
}

export type ComputerEntry = { path: string; size?: number; modified?: number; dir?: boolean };

/** The entries under `path`, `depth` levels down (at most `max`), sub-folders first. */
export async function listComputer(name: string, path = "", depth = 2, pattern?: string, max = 1500) {
  const root = await dirAt(await folder(name), path);
  const out: ComputerEntry[] = [];
  let more = 0;
  const word = pattern?.toLowerCase();
  const walk = async (dir: Dir, prefix: string, level: number) => {
    const here: [string, FileSystemHandle][] = [];
    for await (const e of dir.entries()) here.push(e);
    here.sort(([a, x], [b, y]) => (x.kind === y.kind ? a.localeCompare(b) : x.kind === "directory" ? -1 : 1));
    for (const [entry, h] of here) {
      if (SKIP.test(entry)) continue;
      const at = prefix ? `${prefix}/${entry}` : entry;
      if (h.kind === "directory") {
        if (!word || at.toLowerCase().includes(word)) out.length < max ? out.push({ path: at, dir: true }) : more++;
        if (level < depth) await walk(h as Dir, at, level + 1);
      } else if (!word || at.toLowerCase().includes(word)) {
        if (out.length >= max) {
          more++;
          continue;
        }
        const f = await (h as FileSystemFileHandle).getFile();
        out.push({ path: at, size: f.size, modified: f.lastModified });
      }
    }
  };
  await walk(root, path.replace(/^\/+|\/+$/g, ""), 1);
  return { entries: out, more };
}

/** A file: text for the text files, else base64 (refused past `max` bytes). */
export async function readComputer(name: string, path: string, max = 40 * 1024 * 1024) {
  const f = await (await fileAt(await folder(name), path)).getFile();
  if (f.size > max) throw new Error(`${path} is ${(f.size / 1e6).toFixed(0)} MB: too big to read (${(max / 1e6).toFixed(0)} MB at most).`);
  return TEXT_FILE.test(path) ? { size: f.size, text: (await f.text()).replace(/^\uFEFF/, "") } : { size: f.size, base64: await toBase64(f) };
}

/** A file as a blob (the viewer). */
export const computerBlob = async (name: string, path: string) => (await fileAt(await folder(name), path)).getFile();

export async function writeComputer(name: string, path: string, content: { text?: string; base64?: string }) {
  const root = await folder(name);
  const replaced = await fileAt(root, path).then(() => true, () => false);
  const data = content.text !== undefined ? new TextEncoder().encode(content.text) : fromBase64(content.base64 ?? "");
  const w = await (await fileAt(root, path, true)).createWritable();
  await w.write(data as unknown as BufferSource);
  await w.close();
  return { replaced, size: data.byteLength };
}

/** The actions the server calls (src/tools/chat/files.ts). */
export function computerActions(onWrite?: (folder: string, path: string) => void) {
  return {
    "computer.list": (a: { folder: string; path?: string; depth?: number; pattern?: string }) => listComputer(a.folder, a.path, a.depth, a.pattern),
    "computer.read": (a: { folder: string; path: string; max?: number }) => readComputer(a.folder, a.path, a.max),
    "computer.write": async (a: { folder: string; path: string; text?: string; base64?: string }) => {
      const r = await writeComputer(a.folder, a.path, a);
      onWrite?.(a.folder, a.path);
      return r;
    },
  } as Record<string, (args: any) => Promise<unknown>>;
}
