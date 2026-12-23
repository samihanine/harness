/**
 * The project's files: listed, searched, read whatever their type (text by parts; PDF, Word, PowerPoint, Excel as
 * markdown; pictures and PDF pages as pictures), written, edited, moved, deleted (the user confirms), and changed by
 * scripts the assistant writes (the user approves them). Each change is a version: undo_changes takes it back.
 */
import { z } from "zod";
import { existsSync } from "node:fs";
import { cp, mkdir, readFile as readBytes, rename, rm, stat, writeFile as writeBytes } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileName, IMAGE_FILE, kindOf, reportFolderOf, TEXT_FILE } from "@shared/files";
import { renderPdf } from "@server/capture/browser";
import { READABLE, toMarkdown } from "@server/library/markdown";
import { inProject, resolvePath, tree } from "@server/projects";
import { LANGUAGES, runScript } from "@server/projects/system";
import { revisions, undoRevision } from "@server/projects/versions";
import { base64, tool, type ToolContext } from "../tool";
import { changing, checkDocument } from "./common";

/** Characters of a text given per part (a longer file is read part by part). */
const PART = 24_000;
const MAX_BYTES = 60 * 1024 * 1024;

const TYPES: Record<string, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  pdf: "application/pdf", csv: "text/csv", json: "application/json", md: "text/markdown", mdx: "text/markdown", txt: "text/plain",
  png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", svg: "image/svg+xml", bmp: "image/bmp", ico: "image/x-icon", avif: "image/avif",
};
export const typeOf = (name: string) => TYPES[name.split(".").pop()!.toLowerCase()] ?? (TEXT_FILE.test(name) ? "text/plain" : "application/octet-stream");

const size = (n?: number) => (n === undefined ? "" : n > 1e6 ? ` ${(n / 1e6).toFixed(1)} MB` : n > 1e3 ? ` ${Math.round(n / 1e3)} kB` : ` ${n} B`);
/** A pattern of paths: "*.xlsx", "data/**", or a part of a name. */
export function matcher(pattern: string): (path: string) => boolean {
  if (!/[*?]/.test(pattern)) return (p) => p.toLowerCase().includes(pattern.toLowerCase());
  const glob = new Bun.Glob(pattern.includes("/") ? pattern : `**/${pattern}`);
  return (p) => glob.match(p);
}

/** The files as the assistant reads them: a report's folder in one line (its files have their own tools). */
export async function listing(ctx: Pick<ToolContext, "project">, o: { path?: string; depth?: number; pattern?: string; max?: number } = {}) {
  const start = inProject(ctx.project, o.path ?? "");
  const t = await tree(ctx.project, { path: start, depth: o.pattern ? 30 : (o.depth ?? 3), max: 6000 });
  const inReport = !!reportFolderOf(start);
  let entries = t.entries;
  if (!inReport) entries = entries.filter((e) => !reportFolderOf(e.path)?.inside);
  if (o.pattern) entries = entries.filter((e) => matcher(o.pattern!)(e.path));
  const max = o.max ?? 300;
  const lines = entries.slice(0, max).map((e) => {
    const kind = kindOf(e.path, e.dir);
    const about = kind === "builder" ? " (Power BI report: report_outline)" : kind === "layouts" ? " (slide layouts)" : "";
    return e.dir ? `${e.path}/${about}` : `${e.path}${size(e.size)}${e.modified ? ` ${new Date(e.modified).toISOString().slice(0, 10)}` : ""}`;
  });
  return { lines, more: Math.max(0, entries.length - max), truncated: t.truncated };
}

export const listFiles = tool({
  name: "list_files",
  description: "The files and folders of the project (or of one of its folders): paths, sizes, dates. `pattern` searches the whole tree: a part of a name, or *.xlsx, reports/**.",
  args: z.object({ path: z.string().optional().describe("A folder (default: the whole project)."), depth: z.number().int().min(1).max(10).optional().describe("Default 3."), pattern: z.string().optional() }),
  async run(a, ctx) {
    const l = await listing(ctx, a);
    return `${a.path ? `${inProject(ctx.project, a.path)}/` : "Project"}: ${l.lines.length} entries${l.more ? ` (${l.more} more: narrow with path or pattern)` : ""}${l.truncated ? " (a very big folder: only its first files)" : ""}.\n${l.lines.join("\n") || "(empty)"}`;
  },
});

/** A project file's bytes. */
export async function bytesOf(ctx: Pick<ToolContext, "project">, path: string) {
  const abs = resolvePath(ctx.project, path);
  const s = await stat(abs).catch(() => undefined);
  if (!s) throw new Error(`No file ${inProject(ctx.project, path)} (list_files shows what there is).`);
  if (s.isDirectory()) throw new Error(`${inProject(ctx.project, path)} is a folder: list_files with this path${reportFolderOf(inProject(ctx.project, path)) ? ", or report_outline" : ""}.`);
  if (s.size > MAX_BYTES) throw new Error(`${inProject(ctx.project, path)} is too big to read whole (${size(s.size).trim()}): use a script (run_script) or query_files.`);
  return new Uint8Array(await readBytes(abs));
}

/** Whether bytes look like text (an unknown extension). */
const looksText = (data: Uint8Array) => {
  const head = data.subarray(0, 4000);
  return !head.includes(0) && !new TextDecoder().decode(head).slice(0, -4).includes("\uFFFD");
};

export const readFile = tool({
  name: "read_file",
  description:
    "Read any file of the project. Text files (markdown, JSON, CSV, code…) as they are, by parts (`part`) or lines (`from_line`, `lines`); PDF, Word, PowerPoint and Excel as markdown (an Excel file to change, or a big one: excel_outline / read_excel; its data: query_files); pictures as pictures; `pages`: pictures of a PDF's pages.",
  args: z.object({
    path: z.string(),
    part: z.number().int().min(1).optional().describe("Which part of a long text (default 1)."),
    from_line: z.number().int().min(1).optional(), lines: z.number().int().min(1).max(2000).optional(),
    pages: z.array(z.number().int().min(1)).max(6).optional().describe("A PDF's pages as pictures (1-based)."),
  }),
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    const data = await bytesOf(ctx, path);
    if (IMAGE_FILE.test(path) && !/\.svg$/i.test(path)) return { text: `${path}: a picture (${size(data.byteLength).trim()}).`, images: [{ mediaType: typeOf(path), data: base64(data) }] };
    if (a.pages?.length) {
      if (!/\.pdf$/i.test(path)) throw new Error("pages: for a PDF only (a PowerPoint's slides: read_powerpoint).");
      ctx.status("Drawing the pages…");
      const pics = await renderPdf(data, a.pages, 1100);
      return { text: `${path}: pages ${a.pages.join(", ")}.`, images: pics.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
    }
    let text: string;
    if (TEXT_FILE.test(path) || (!READABLE.test(path) && looksText(data))) text = new TextDecoder().decode(data).replace(/^\uFEFF/, "");
    else if (READABLE.test(path)) text = await toMarkdown(path, data).catch((e) => { throw new Error(`${path} cannot be read as text (${e instanceof Error ? e.message : e}): try a script.`); });
    else throw new Error(`${path} is a binary file (${size(data.byteLength).trim()}): read it with a script (run_script), e.g. a Python module for this format.`);
    if (a.from_line) {
      const all = text.split("\n");
      const to = Math.min(all.length, a.from_line + (a.lines ?? 200) - 1);
      return `${path}, lines ${a.from_line}–${to} of ${all.length}:\n\n${all.slice(a.from_line - 1, to).join("\n")}`;
    }
    const parts = Math.max(1, Math.ceil(text.length / PART));
    const part = Math.min(a.part ?? 1, parts);
    return `${path}: ${text.length.toLocaleString("en")} characters${parts > 1 ? `, part ${part} of ${parts}` : ""}.\n\n${text.slice((part - 1) * PART, part * PART) || "(empty)"}`;
  },
});

export const searchFiles = tool({
  name: "search_files",
  description: "Search a text (or a regular expression) in the project's text files: each match with its file and line. `files` limits where (*.mdx, reports/**).",
  args: z.object({ query: z.string().min(1), regex: z.boolean().optional(), files: z.string().optional(), max: z.number().int().min(1).max(300).optional() }),
  async run(a, ctx) {
    const re = new RegExp(a.regex ? a.query : a.query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
    const t = await tree(ctx.project, { max: 12_000 });
    const match = a.files ? matcher(a.files) : () => true;
    const out: string[] = [];
    const max = a.max ?? 80;
    let found = 0;
    for (const e of t.entries) {
      if (e.dir || !TEXT_FILE.test(e.path) || (e.size ?? 0) > 5e6 || !match(e.path)) continue;
      const text = await readBytes(resolvePath(ctx.project, e.path), "utf8").catch(() => "");
      if (!re.test(text)) continue;
      text.split("\n").forEach((l, i) => {
        if (!re.test(l)) return;
        found++;
        if (out.length < max) out.push(`${e.path}:${i + 1}: ${l.trim().slice(0, 240)}`);
      });
    }
    return `${found} match(es)${found > out.length ? `, the first ${out.length}` : ""}.\n${out.join("\n")}`;
  },
});

/** Files with their own tools are not written as text. */
function textOnly(path: string) {
  if (/\.(xlsx|xlsm)$/i.test(path)) throw new Error(`${path}: an Excel file is made with create_document and changed with edit_excel, or by a script.`);
  if (!TEXT_FILE.test(path) && /\.(pdf|docx|pptx|pbix|png|jpe?g|gif|zip)$/i.test(path)) throw new Error(`${path} is not a text file: make it with export_document or a script (run_script).`);
}

export const writeFile = tool({
  name: "write_file",
  description: "Write a text file of the project whole (markdown, .mdx analysis, -presenter.md, layout JSON, CSV, JSON, code…); folders are made. A known document is checked: what is wrong is said, fix it. To change a part of a file, prefer edit_file.",
  args: z.object({ path: z.string(), text: z.string() }),
  changes: true,
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    textOnly(path);
    const abs = resolvePath(ctx.project, path);
    const had = existsSync(abs);
    await changing(ctx, `${had ? "Rewrite" : "Write"} ${path}`, [path], async () => (await mkdir(dirname(abs), { recursive: true }), await writeBytes(abs, a.text)));
    const check = await checkDocument(ctx.project, path);
    return `${had ? "Rewritten" : "Written"}: ${path}.${check ? `\n${check}` : ""}`;
  },
});

export const editFile = tool({
  name: "edit_file",
  description: "Change parts of a text file: each edit replaces `old` (exact text, found once — or `all`) by `new`. All or none.",
  args: z.object({ path: z.string(), edits: z.array(z.object({ old: z.string().min(1), new: z.string(), all: z.boolean().optional() })).min(1).max(60) }),
  changes: true,
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    textOnly(path);
    const raw = new TextDecoder().decode(await bytesOf(ctx, path));
    const windows = raw.includes("\r\n");
    let text = windows ? raw.replace(/\r\n/g, "\n") : raw;
    a.edits.forEach((e, i) => {
      const old = e.old.replace(/\r\n/g, "\n");
      const n = text.split(old).length - 1;
      if (!n) throw new Error(`Edit ${i + 1}: this text is not in ${path} (nothing was changed). Read the file again and copy it exactly.`);
      if (n > 1 && !e.all) throw new Error(`Edit ${i + 1}: this text is ${n} times in ${path} (nothing was changed): give more of it, or all: true.`);
      text = text.split(old).join(e.new.replace(/\r\n/g, "\n"));
    });
    await changing(ctx, `Edit ${path}`, [path], () => writeBytes(resolvePath(ctx.project, path), windows ? text.replace(/\n/g, "\r\n") : text));
    const check = await checkDocument(ctx.project, path);
    return `Changed: ${path} (${a.edits.length} edit(s)).${check ? `\n${check}` : ""}`;
  },
});

export const moveFile = tool({
  name: "move_file",
  description: "Rename, move or copy a file or a folder of the project, of any type — a picture or a file the user attached, too (never over an existing one). `to`: the new path, or an existing folder to put it in.",
  args: z.object({ from: z.string(), to: z.string(), copy: z.boolean().optional() }),
  changes: true,
  async run(a, ctx) {
    const from = inProject(ctx.project, a.from), into = inProject(ctx.project, a.to);
    const src = resolvePath(ctx.project, from), target = resolvePath(ctx.project, into);
    // An existing folder (or a path ending with /): put in it, under its own name.
    const inside = src.toLowerCase() !== target.toLowerCase() && (/[\\/]$/.test(a.to) || (existsSync(target) && (await stat(target)).isDirectory()));
    const to = inside ? [into, fileName(from)].filter(Boolean).join("/") : into;
    const dst = resolvePath(ctx.project, to);
    if (!from || !existsSync(src)) throw new Error(`No file ${from}.`);
    if (existsSync(dst) && src.toLowerCase() !== dst.toLowerCase()) throw new Error(`${to} exists already.`);
    await changing(ctx, `${a.copy ? "Copy" : "Move"} ${from} to ${to}`, [from, to], async () => {
      await mkdir(dirname(dst), { recursive: true });
      if (a.copy) await cp(src, dst, { recursive: true });
      else await rename(src, dst);
    });
    if (!a.copy) ctx.effect("moved", { from, to });
    return `${a.copy ? "Copied" : "Moved"}: ${from} → ${to}.`;
  },
});

export const deleteFiles = tool({
  name: "delete_files",
  description: "Delete files or folders of the project (the user is asked to confirm; undo_changes brings them back).",
  args: z.object({ paths: z.array(z.string()).min(1).max(100) }),
  changes: true,
  async run(a, ctx) {
    const paths = a.paths.map((p) => inProject(ctx.project, p));
    for (const p of paths) if (!p || !existsSync(resolvePath(ctx.project, p))) throw new Error(`No file ${p || "(the project itself)"}.`);
    await ctx.approve({ kind: "delete", title: paths.length === 1 ? `Delete ${paths[0]}?` : `Delete ${paths.length} files or folders?`, detail: paths.join("\n") });
    await changing(ctx, `Delete ${paths.join(", ")}`, paths, async () => {
      for (const p of paths) await rm(resolvePath(ctx.project, p), { recursive: true, force: true });
    });
    return `Deleted: ${paths.join(", ")}.`;
  },
});

export const runScriptTool = tool({
  name: "run_script",
  description:
    "Write and run a script in the project's folder: python (pandas, openpyxl… when installed), javascript (Bun: node modules such as fs), or shell. For what no other tool does: transform or merge many files, compute on big data, read an unusual format, make a file of any type. It reads and writes the project's files by relative paths and prints what you need. The user approves it first; the files it changes are versions (undo_changes).",
  args: z.object({ language: z.enum(LANGUAGES), code: z.string().min(1), purpose: z.string().max(200).describe("What it does, in a few words for the user."), seconds: z.number().int().min(1).max(1800).optional().describe("Time allowed (default 120).") }),
  changes: true,
  async run(a, ctx) {
    await ctx.approve({ kind: "script", title: a.purpose, detail: a.code, language: a.language });
    ctx.status(`Running a ${a.language} script…`);
    const { value: r, changed, partial } = await changing(ctx, `Script: ${a.purpose}`, undefined, () => runScript({ language: a.language, code: a.code, cwd: ctx.project.path, seconds: a.seconds, signal: ctx.signal }));
    const checks = (await Promise.all(changed.filter((p) => /-(trainer\.json|presenter\.md)$|\.mdx$/i.test(p)).slice(0, 5).map(async (p) => [p, await checkDocument(ctx.project, p)] as const))).filter(([, c]) => c);
    const text = [
      r.stopped ? `The script was ${r.stopped}.` : r.code ? `The script failed (exit code ${r.code}).` : `Done in ${(r.ms / 1000).toFixed(1)} s.`,
      r.out.trim() && `Output:\n${r.out.trim()}`,
      r.err.trim() && `Errors:\n${r.err.trim()}`,
      changed.length ? `Files changed: ${changed.slice(0, 60).join(", ")}${changed.length > 60 ? ` (+${changed.length - 60})` : ""}.${partial ? " (Some files are too big to be undone.)" : ""}` : "No file changed.",
      ...checks.map(([p, c]) => `${p}: ${c}`),
    ].filter(Boolean).join("\n\n");
    if (r.stopped || r.code) throw new Error(text);
    return text;
  },
});

export const undoChanges = tool({
  name: "undo_changes",
  description: "Take back the last change(s) of the project's files made in this conversation, or one version of the list (`list: true` shows them). Files changed since by someone else are left alone.",
  args: z.object({ steps: z.number().int().min(1).max(20).optional(), version: z.number().int().optional(), list: z.boolean().optional() }),
  changes: true,
  async run(a, ctx) {
    if (a.list) return revisions(ctx.project.id, 30).map((r) => `${r.id} ${r.created_at} ${r.label}${r.conversation_id === ctx.conversation.id ? "" : " (not this conversation)"}${r.undone ? " (undone)" : ""}: ${r.files.slice(0, 6).join(", ")}${r.files.length > 6 ? "…" : ""}`).join("\n") || "No version yet.";
    const said: string[] = [];
    for (let i = 0; i < (a.version ? 1 : (a.steps ?? 1)); i++) {
      try {
        const r = await undoRevision(ctx.project, a.version ? { revision: a.version } : { conversationId: ctx.conversation.id });
        ctx.effect("files", r.restored);
        said.push(`Undone "${r.label}": ${r.restored.join(", ") || "nothing left to restore"}${r.kept.length ? `; left as they are (changed since): ${r.kept.join(", ")}` : ""}.`);
      } catch (e) {
        if (!said.length) throw e;
        break;
      }
    }
    return said.join("\n");
  },
});

export const FILE_TOOLS = [listFiles, readFile, searchFiles, writeFile, editFile, moveFile, deleteFiles, runScriptTool, undoChanges];
/** What Claude Code does with its own tools (server/llm/claude-code.ts). */
export const NATIVE_TOOLS = new Set([listFiles, searchFiles, writeFile, editFile, runScriptTool].map((t) => t.name));
