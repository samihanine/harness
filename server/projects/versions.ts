/**
 * Every change of a project's files can be taken back: before a tool, a script or a save changes files, their content
 * is kept (.local/versions, one blob per content, named by its hash), then what really changed is written as a revision
 * (server/db/schema.ts: before / after per file). Undo puts the files back unless someone changed them since.
 */
import { createHash } from "node:crypto";
import { existsSync } from "node:fs";
import { mkdir, readFile, rm, stat, writeFile, readdir } from "node:fs/promises";
import { dirname, join } from "node:path";
import { DATA_DIR } from "../settings";
import { row, rows, run } from "../db";
import { inProject, cleanPath, resolvePath, tree, type ProjectRow } from "./index";

const DIR = join(DATA_DIR, "versions");
const KEEP_DAYS = 60;
/** Bigger files are not kept (a script that changes one is told so). */
const MAX_FILE = 60 * 1024 * 1024;
const MAX_TOTAL = 800 * 1024 * 1024;
const MAX_FILES = 8000;

const blobOf = (hash: string) => join(DIR, hash.slice(0, 2), hash);
/** Known hashes by path, size and date: only files changed since are read again. */
const known = new Map<string, { size: number; modified: number; hash: string }>();

/** Keeps a file's content; its hash (undefined: no such file, or too big). */
async function keep(abs: string): Promise<string | undefined> {
  const s = await stat(abs).catch(() => undefined);
  if (!s?.isFile() || s.size > MAX_FILE) return undefined;
  const k = known.get(abs);
  if (k && k.size === s.size && k.modified === s.mtimeMs && existsSync(blobOf(k.hash))) return k.hash;
  const data = await readFile(abs);
  const hash = createHash("sha256").update(data).digest("hex");
  const blob = blobOf(hash);
  if (!existsSync(blob)) await mkdir(dirname(blob), { recursive: true }), await writeFile(blob, data);
  known.set(abs, { size: s.size, modified: s.mtimeMs, hash });
  return hash;
}

type Snapshot = { files: Map<string, string | undefined>; partial: boolean };

/** The files of these paths (a folder: everything in it; none: the whole project), kept as they are now. */
async function snapshot(p: ProjectRow, paths?: string[]): Promise<Snapshot> {
  const files = new Map<string, string | undefined>();
  let partial = false;
  let total = 0;
  const folder = async (path: string) => {
    const t = await tree(p, { path, max: MAX_FILES });
    partial ||= t.truncated;
    for (const e of t.entries) {
      if (e.dir) continue;
      total += e.size ?? 0;
      if (total > MAX_TOTAL || (e.size ?? 0) > MAX_FILE) {
        partial = true;
        continue;
      }
      files.set(e.path, await keep(resolvePath(p, e.path)));
    }
  };
  if (!paths) await folder("");
  else
    for (const raw of paths) {
      const path = inProject(p, raw);
      const abs = resolvePath(p, path);
      const s = await stat(abs).catch(() => undefined);
      if (s?.isDirectory()) await folder(path);
      else {
        if (s && s.size > MAX_FILE) partial = true;
        files.set(path, await keep(abs));
      }
    }
  return { files, partial };
}

export type Tracking = { project: ProjectRow; paths?: string[]; before: Snapshot };

/** Before a change of these paths (none given: anything may change, as with a script). */
export const beginChange = async (project: ProjectRow, paths?: string[]): Promise<Tracking> => ({ project, paths, before: await snapshot(project, paths) });

export type ChangeDone = { revision?: number; changed: string[]; partial: boolean };

/** After it: what changed, kept as a revision (none when nothing did). */
export async function endChange(t: Tracking, o: { label: string; conversationId?: string }): Promise<ChangeDone> {
  const after = await snapshot(t.project, t.paths);
  const all = new Set([...t.before.files.keys(), ...after.files.keys()]);
  const changed = [...all].filter((f) => t.before.files.get(f) !== after.files.get(f));
  const partial = t.before.partial || after.partial;
  if (!changed.length) return { changed, partial };
  const revision = row<{ id: number }>("INSERT INTO revision (project_id, conversation_id, label) VALUES (?, ?, ?) RETURNING id", t.project.id, o.conversationId ?? null, o.label.slice(0, 200))!.id;
  for (const f of changed) run("INSERT INTO revision_file (revision_id, path, before, after) VALUES (?, ?, ?, ?)", revision, f, t.before.files.get(f) ?? null, after.files.get(f) ?? null);
  run("UPDATE project SET updated_at = CURRENT_TIMESTAMP WHERE id = ?", t.project.id);
  return { revision, changed: changed.sort(), partial };
}

/** Runs a change of these paths, kept as a revision (also when it fails half-way: it can then be undone). */
export async function tracked<T>(project: ProjectRow, o: { label: string; conversationId?: string; paths?: string[] }, fn: () => Promise<T>): Promise<T> {
  const t = await beginChange(project, o.paths);
  try {
    return await fn();
  } finally {
    await endChange(t, o);
  }
}

export type RevisionRow = { id: number; conversation_id: string | null; label: string; undone: number; created_at: string; files: string[] };

export const revisions = (projectId: number, limit = 50) =>
  rows<Omit<RevisionRow, "files">>("SELECT id, conversation_id, label, undone, created_at FROM revision WHERE project_id = ? ORDER BY id DESC LIMIT ?", projectId, limit).map((r) => ({ ...r, files: rows<{ path: string }>("SELECT path FROM revision_file WHERE revision_id = ? ORDER BY path", r.id).map((f) => f.path) }));

/**
 * Takes back a revision (default: the last one, of the conversation when given). Files changed since by someone else
 * are left alone and said.
 */
export async function undoRevision(project: ProjectRow, o: { revision?: number; conversationId?: string } = {}) {
  const r = o.revision
    ? row<{ id: number; label: string }>("SELECT id, label FROM revision WHERE id = ? AND project_id = ? AND undone = 0", o.revision, project.id)
    : row<{ id: number; label: string }>(`SELECT id, label FROM revision WHERE project_id = ? AND undone = 0${o.conversationId ? " AND conversation_id = ?" : ""} ORDER BY id DESC LIMIT 1`, project.id, ...(o.conversationId ? [o.conversationId] : []));
  if (!r) throw Object.assign(new Error("Nothing to undo."), { status: 400 });
  const restored: string[] = [];
  const kept: string[] = [];
  for (const f of rows<{ path: string; before: string | null; after: string | null }>("SELECT path, before, after FROM revision_file WHERE revision_id = ?", r.id)) {
    const abs = resolvePath(project, f.path);
    const now = (await keep(abs)) ?? null;
    if (now !== f.after || (f.before && !existsSync(blobOf(f.before)))) {
      if (now !== f.before) kept.push(f.path);
      continue;
    }
    if (f.before) await mkdir(dirname(abs), { recursive: true }), await writeFile(abs, await readFile(blobOf(f.before)));
    else {
      await rm(abs, { force: true });
      await removeEmpty(project, dirname(abs));
    }
    restored.push(f.path);
  }
  if (!restored.length && kept.length) throw Object.assign(new Error(`Not undone: ${kept.join(", ")} changed since "${r.label}".`), { status: 409 });
  run("UPDATE revision SET undone = 1 WHERE id = ?", r.id);
  return { revision: r.id, label: r.label, restored, kept };
}

/** Folders left empty by an undo go too (never the project's own). */
async function removeEmpty(project: ProjectRow, dir: string) {
  let d = dir;
  while (d.length > project.path.length && d.startsWith(project.path)) {
    if ((await readdir(d).catch(() => ["x"])).length) return;
    await rm(d, { recursive: true, force: true });
    d = dirname(d);
  }
}

/** A file as it was before (or after) a revision. */
export async function versionOf(project: ProjectRow, revision: number, path: string, side: "before" | "after" = "before") {
  const f = row<{ before: string | null; after: string | null }>("SELECT f.before, f.after FROM revision_file f JOIN revision r ON r.id = f.revision_id WHERE r.id = ? AND r.project_id = ? AND f.path = ?", revision, project.id, cleanPath(path));
  const hash = f?.[side];
  return hash && existsSync(blobOf(hash)) ? new Uint8Array(await readFile(blobOf(hash))) : undefined;
}

/** Old revisions and the contents nothing names any more go (at start). */
export async function cleanVersions() {
  run(`DELETE FROM revision WHERE created_at < datetime('now', '-${KEEP_DAYS} days')`);
  const used = new Set(rows<{ h: string }>("SELECT before AS h FROM revision_file WHERE before IS NOT NULL UNION SELECT after FROM revision_file WHERE after IS NOT NULL").map((r) => r.h));
  for (const d of await readdir(DIR).catch(() => [] as string[]))
    for (const h of await readdir(join(DIR, d)).catch(() => [] as string[])) if (!used.has(h)) await rm(join(DIR, d, h), { force: true });
}
