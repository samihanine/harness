/**
 * Projects: folders of the computer the server reads and writes directly (the app runs on the user's own computer).
 * Every path a tool, a route or the screen gives is resolved here, inside the project's folder only (links followed),
 * never into the app's own data (.local holds the database and the tokens; its projects are the exception).
 */
import { existsSync, realpathSync as realpath, statSync } from "node:fs";
import { cp, mkdir, readdir, rename, stat } from "node:fs/promises";
import { homedir } from "node:os";
import { basename, dirname, isAbsolute, join, parse, relative, resolve, sep } from "node:path";
import type { TreeEntry } from "@shared/files";
import { REPORT_PART } from "@shared/folders";
import { DATA_DIR } from "../settings";
import { currentUserId, row, rows, run } from "../db";

export type ProjectRow = { id: number; owner_id: number; name: string; path: string; kind: "project" | "scratch" | "teams"; managed: number; instructions: string | null; favorites: string | null; excluded: string | null; commands: number; pinned: number; created_at: string; updated_at: string };

export const PROJECTS_DIR = join(DATA_DIR, "projects");
const TRASH = join(DATA_DIR, "trash");

/** The native one gives a file's own case on Windows. */
const realpathSync = realpath.native;

const notFound = (m: string) => Object.assign(new Error(m), { status: 404 });
const refused = (m: string) => Object.assign(new Error(m), { status: 400 });

/** `child` is `parent` or inside it (Windows and macOS: whatever the case). */
export function inside(parent: string, child: string) {
  const fold = process.platform === "linux" ? (s: string) => s : (s: string) => s.toLowerCase();
  const r = relative(fold(parent), fold(child));
  return r === "" || (!r.startsWith(`..${sep}`) && r !== ".." && !isAbsolute(r));
}

/** A path with its links followed, also when its end does not exist yet. */
function real(path: string): string {
  let p = path;
  const rest: string[] = [];
  while (!existsSync(p)) {
    const up = dirname(p);
    if (up === p) return path;
    rest.unshift(basename(p));
    p = up;
  }
  return join(realpathSync(p), ...rest);
}

/** The app's own data and .env: never a project's files. */
function isPrivate(path: string) {
  const data = real(resolve(DATA_DIR));
  return (inside(data, path) && !inside(real(resolve(PROJECTS_DIR)), path)) || path === real(resolve(process.cwd(), ".env"));
}

/* ------------------------------------------ Rows ------------------------------------------ */

export function projectRow(id: number, userId = currentUserId()): ProjectRow {
  const p = row<ProjectRow>("SELECT * FROM project WHERE id = ? AND owner_id = ?", id, userId);
  if (!p) throw notFound("No such project.");
  return p;
}

const safeName = (s: string) => s.replace(/[\\/:*?"<>|.]/g, " ").replace(/\s+/g, " ").trim().slice(0, 60) || "Project";

/** Checks a folder chosen as a project: it exists, and is neither a whole disk, nor the home folder, nor the app's data. */
export function checkFolder(path: string) {
  const abs = path.trim().replace(/^~(?=[\\/]|$)/, homedir());
  if (!isAbsolute(abs)) throw refused("Give the folder's whole path (e.g. C:\\Users\\me\\Documents\\Sales).");
  if (!existsSync(abs) || !statSync(abs).isDirectory()) throw refused(`No folder at ${abs}.`);
  const r = realpathSync(abs);
  if (r === parse(r).root || r === real(homedir())) throw refused("Choose a folder of its own, not a whole disk or your home folder.");
  if (isPrivate(r)) throw refused("This folder is the app's own data.");
  return r;
}

export async function createProject(o: { name?: string; path?: string; kind?: ProjectRow["kind"]; instructions?: string }): Promise<ProjectRow> {
  const kind = o.kind ?? "project";
  if (o.path) {
    const path = checkFolder(o.path);
    const known = row<{ id: number }>("SELECT id FROM project WHERE owner_id = ? AND path = ? AND kind = 'project'", currentUserId(), path);
    if (known) return projectRow(known.id);
    const id = row<{ id: number }>("INSERT INTO project (owner_id, name, path, kind, managed, instructions) VALUES (?, ?, ?, ?, 0, ?) RETURNING id", currentUserId(), o.name?.trim() || basename(path), path, kind, o.instructions ?? null)!.id;
    return projectRow(id);
  }
  const name = o.name?.trim() || (kind === "scratch" ? "Conversation" : "New project");
  const id = row<{ id: number }>("INSERT INTO project (owner_id, name, path, kind, managed, instructions) VALUES (?, ?, '', ?, 1, ?) RETURNING id", currentUserId(), name, kind, o.instructions ?? null)!.id;
  const path = join(PROJECTS_DIR, kind === "scratch" ? `chat-${id}` : `${safeName(name)}-${id}`);
  await mkdir(path, { recursive: true });
  run("UPDATE project SET path = ? WHERE id = ?", realpathSync(path), id);
  return projectRow(id);
}

/** Removes a project and its conversations. The user's own folder stays; one made by the app goes to .local/trash. */
export async function removeProject(id: number) {
  const p = projectRow(id);
  // Its Teams assistant goes with it, and the folders its chats worked in (rows only: the files are in the project's).
  for (const m of rows<{ id: number }>("SELECT id FROM messenger WHERE project_id = ?", id)) {
    for (const c of rows<{ project_id: number }>("SELECT project_id FROM conversation WHERE id LIKE ? AND project_id IS NOT NULL", `teams:${m.id}:%`)) run("DELETE FROM project WHERE id = ? AND kind = 'teams'", c.project_id);
    run("DELETE FROM messenger WHERE id = ?", m.id);
  }
  run("DELETE FROM conversation WHERE project_id = ?", id);
  run("DELETE FROM project WHERE id = ?", id);
  if (p.managed && inside(real(resolve(PROJECTS_DIR)), real(p.path)) && existsSync(p.path)) {
    await mkdir(TRASH, { recursive: true });
    await rename(p.path, join(TRASH, `${Date.now()}-${basename(p.path)}`)).catch(() => undefined);
  }
}

/** The title of a conversation before its first message. */
export const NEW_TITLE = "New conversation";

type ConversationFolder = { id: string; project_id: number | null; title: string; screen: string };

/**
 * A Teams assistant's project (made when it has none); each of its chats works in a folder of its own inside it, Teams/<chat>
 * (a chat never sees another's files, nor the project's unless the assistant may read them).
 */
export async function folderOfMessenger(messengerId: number, chat?: { conversationId: string; name: string }): Promise<ProjectRow> {
  const m = row<{ name: string; project_id: number | null }>("SELECT name, project_id FROM messenger WHERE id = ? AND owner_id = ?", messengerId, currentUserId());
  if (!m) throw notFound("No such Teams assistant.");
  let own = m.project_id ? row<ProjectRow>("SELECT * FROM project WHERE id = ?", m.project_id) : undefined;
  if (!own) {
    own = await createProject({ name: m.name });
    run("UPDATE messenger SET project_id = ? WHERE id = ?", own.id, messengerId);
  }
  if (!chat) return own;
  const id = row<{ id: number }>("INSERT INTO project (owner_id, name, path, kind, managed) VALUES (?, ?, '', 'teams', 1) RETURNING id", currentUserId(), chat.name)!.id;
  const path = join(own.path, "Teams", `${safeName(chat.name)}-${id}`);
  await mkdir(path, { recursive: true });
  run("UPDATE project SET path = ? WHERE id = ?", realpathSync(path), id);
  run("UPDATE conversation SET project_id = ? WHERE id = ?", id, chat.conversationId);
  return projectRow(id);
}

/** The folder a conversation works in (its project's, or one of its own made at its first use). */
export async function folderOfConversation(conversationId: string): Promise<ProjectRow> {
  const c = row<ConversationFolder>("SELECT id, project_id, title, screen FROM conversation WHERE id = ? AND owner_id = ?", conversationId, currentUserId());
  if (!c) throw notFound("No such conversation.");
  if (c.project_id) return projectRow(c.project_id);
  const teams = c.screen === "teams" ? c.id.match(/^teams:(\d+):/)?.[1] : undefined;
  if (teams) return folderOfMessenger(Number(teams), { conversationId, name: row<{ name: string | null }>("SELECT name FROM messenger_chat WHERE messenger_id = ? AND chat_id = ?", Number(teams), c.id.split(":").slice(2).join(":"))?.name ?? "Chat" });
  const p = await createProject({ name: c.title, kind: "scratch" });
  run("UPDATE conversation SET project_id = ? WHERE id = ?", p.id, conversationId);
  return p;
}

/** Moves a conversation into a project: the files of its own folder are copied there (a taken name gets a number). */
export async function moveConversation(conversationId: string, projectId: number) {
  const from = await folderOfConversation(conversationId);
  const to = projectRow(projectId);
  if (from.id === to.id) return { copied: [] as string[], renamed: {} as Record<string, string> };
  const copied: string[] = [];
  const renamed: Record<string, string> = {};
  if (from.kind === "scratch") {
    for (const e of await readdir(from.path).catch(() => [] as string[])) {
      const name = await freeName(to, e);
      await cp(join(from.path, e), join(to.path, name), { recursive: true });
      copied.push(name);
      if (name !== e) renamed[e] = name;
    }
  }
  // Claude Code keeps its sessions by folder: it starts again from the messages.
  run("UPDATE conversation SET project_id = ?, claude_session = NULL WHERE id = ?", to.id, conversationId);
  if (from.kind === "scratch") await removeProject(from.id);
  return { copied, renamed };
}

/** Projects of the user, the pinned first, then the last used. */
export const listProjects = () =>
  rows<ProjectRow & { conversations: number }>(
    "SELECT p.*, (SELECT count(*) FROM conversation c WHERE c.project_id = p.id) AS conversations FROM project p WHERE owner_id = ? AND kind = 'project' ORDER BY pinned DESC, max(p.updated_at, coalesce((SELECT max(updated_at) FROM conversation c WHERE c.project_id = p.id), '')) DESC",
    currentUserId(),
  );

/* ------------------------------------------ Paths ------------------------------------------ */

/**
 * A project may be a report's folder itself (the `.Report` folder of a Power BI project, opened as is). Its report is then
 * shown and named as anywhere else, `<Name>.Report/…`, though that folder is the project's own: this is that name.
 */
export function rootReport(p: Pick<ProjectRow, "path">): string | undefined {
  const name = basename(p.path);
  if (!existsSync(join(p.path, "definition.pbir")) && !(/\.Report$/i.test(name) && existsSync(join(p.path, "report.json")))) return undefined;
  return /\.Report$/i.test(name) ? name : `${name}.Report`;
}
/** A relative path of the disk as the project shows it (a part of its own report, under the report's name). */
const shownPath = (root: string | undefined, path: string) => (root && REPORT_PART.test(path) ? `${root}/${path}` : path);
/** A path the project shows, as it is on the disk. */
function diskPath(p: Pick<ProjectRow, "path">, path: string) {
  const root = rootReport(p);
  const [first, ...rest] = path.split("/");
  return root && first.toLowerCase() === root.toLowerCase() && !existsSync(join(p.path, first)) ? rest.join("/") : path;
}

/** A path as the project shows it: relative, "/" separated. */
export const cleanPath = (path: string) => path.replace(/\\/g, "/").replace(/^\.?\/+/, "").replace(/\/+/g, "/").replace(/\/$/, "");

/**
 * A path as given by the AI (Claude Code uses absolute ones) as the tree shows it: a tab, a version and the tree's entry
 * are then the same file. On Windows and macOS, with the case it has on the disk.
 */
export function inProject(p: Pick<ProjectRow, "path">, path: string) {
  const abs = isAbsolute(path) || /^[a-z]:[\\/]/i.test(path);
  const report = rootReport(p);
  const disk = abs ? "" : diskPath(p, cleanPath(path));
  // The project's own report, by its name, its whole path or ".".
  if (report && (abs ? real(resolve(path)) === real(p.path) : cleanPath(path) && (!disk || disk === "."))) return report;
  const target = abs ? resolve(path) : resolve(p.path, disk || ".");
  if (!abs && (process.platform === "linux" || !existsSync(target))) return shownPath(report, disk);
  const root = real(p.path);
  return inside(root, real(target)) ? shownPath(report, relative(root, real(target)).split(sep).join("/")) : cleanPath(path);
}

/** The absolute path of a file of the project (`path` relative, or absolute inside it); refused outside. */
export function resolvePath(p: Pick<ProjectRow, "path">, path: string) {
  const abs = isAbsolute(path) || /^[a-z]:[\\/]/i.test(path) ? resolve(path) : resolve(p.path, diskPath(p, cleanPath(path)) || ".");
  const root = real(p.path);
  const target = real(abs);
  if (!inside(root, target)) throw refused(`"${path}" is outside the project's folder.`);
  if (isPrivate(target)) throw refused(`"${path}" is the app's own data.`);
  return target;
}

/** An absolute path as the project's relative one. */
export const relativePath = (p: Pick<ProjectRow, "path">, abs: string) => shownPath(rootReport(p), relative(real(p.path), real(abs)).split(sep).join("/"));

/** The path as it can be created: "Sales.xlsx", else "Sales (2).xlsx"… */
export async function freeName(p: Pick<ProjectRow, "path">, path: string) {
  const clean = cleanPath(path);
  const m = clean.match(/^(.*?)((?:-trainer\.json|-presenter\.md|-layout|\.[^./]+)?)$/i)!;
  for (let n = 1; ; n++) {
    const name = n === 1 ? clean : `${m[1]} (${n})${m[2]}`;
    if (!existsSync(resolvePath(p, name))) return name;
  }
}

/* ------------------------------------------- Tree ------------------------------------------- */

/** Folders and files never listed nor versioned (tools' own, caches, Office's locks). */
export const IGNORED = /(^|\/)(node_modules|\.git|\.svn|__pycache__|\.venv|venv|\.pbi|\.mypy_cache|\.pytest_cache|\.ipynb_checkpoints|\.claude|\$RECYCLE\.BIN|\.DS_Store|Thumbs\.db|desktop\.ini|~\$[^/]*)$/i;

/** The project's files and folders (breadth first, so a huge folder is cut at its deepest level). */
export async function tree(p: Pick<ProjectRow, "path">, o: { path?: string; depth?: number; max?: number } = {}): Promise<{ entries: TreeEntry[]; truncated: boolean }> {
  const max = o.max ?? 4000;
  const start = cleanPath(o.path ?? "");
  const entries: TreeEntry[] = [];
  let level = [start];
  let truncated = false;
  const report = rootReport(p);
  if (report && !start) entries.push({ path: report, dir: true });
  for (let d = 0; level.length && d < (o.depth ?? 30) && !truncated; d++) {
    const next: string[] = [];
    for (const dir of level) {
      const list = await readdir(resolvePath(p, dir || "."), { withFileTypes: true }).catch(() => []);
      for (const e of list) {
        const path = dir ? `${dir}/${e.name}` : shownPath(report, e.name);
        if (IGNORED.test(path)) continue;
        if (entries.length >= max) {
          truncated = true;
          break;
        }
        // Links are not followed here (a link to a parent folder would go round); reading one is checked by resolvePath.
        if (e.isDirectory()) entries.push({ path, dir: true }), next.push(path);
        else if (e.isFile()) {
          const s = await stat(resolvePath(p, path)).catch(() => undefined);
          if (s) entries.push({ path, size: s.size, modified: Math.round(s.mtimeMs) });
        }
      }
      if (truncated) break;
    }
    level = next;
  }
  entries.sort((a, b) => a.path.localeCompare(b.path, undefined, { numeric: true, sensitivity: "base" }));
  return { entries, truncated };
}

/** The sub-folders of a folder of the computer (choosing a project when the system's own dialog cannot open). */
export async function browseFolders(path?: string) {
  const here = path?.trim() ? resolve(path.trim().replace(/^~(?=[\\/]|$)/, homedir())) : homedir();
  const list = await readdir(here, { withFileTypes: true }).catch(() => {
    throw refused(`This folder cannot be read: ${here}`);
  });
  const up = dirname(here);
  return { path: here, parent: up === here ? undefined : up, folders: list.filter((e) => e.isDirectory() && !e.name.startsWith(".") && !e.name.startsWith("$")).map((e) => ({ name: e.name, path: join(here, e.name) })).sort((a, b) => a.name.localeCompare(b.name)) };
}
