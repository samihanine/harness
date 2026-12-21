/**
 * The general chat's files: those attached in the chat (file ids) and those of the folders the user opened on their
 * computer (the browser holds the access: each operation is a screen action, computer.list / read / write). Text files
 * (markdown, JSON, CSV…) are read and written as they are; the others are read as markdown (PDF, Word, PowerPoint,
 * Excel) or as pictures (images, PDF pages). An Excel file to change becomes a workbook (edit_excel), written back
 * whole; any document of the app can be written to the computer or sent with the answer.
 */
import { z } from "zod";
import { IMAGE_FILE, TEXT_FILE, type ComputerFolder } from "@shared/tabs";
import type { FileRef } from "@shared/types";
import { row } from "@server/db";
import { readStoredFile, saveFile } from "@server/files";
import { renderPdf } from "@server/capture/browser";
import { toMarkdown } from "@server/library/markdown";
import { importFile as importSource } from "@server/analysis/sources";
import { serverReportFromPbix } from "@server/folders/report";
import { safePath } from "@server/folders/store";
import { createWorkbook, loadBook, outlineBook } from "@server/workbook/engine";
import { attachmentData } from "@server/teams/documents";
import { adoptItem } from "../db/sql";
import { base64, tool, type ToolContext } from "../tool";

/** Characters of a text given per part (a longer file is read part by part). */
const PART = 24_000;
const MAX_BYTES = 40 * 1024 * 1024;

const TYPES: Record<string, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  pdf: "application/pdf",
  csv: "text/csv",
  json: "application/json",
  md: "text/markdown",
  txt: "text/plain",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
  svg: "image/svg+xml",
};
export const typeOf = (name: string) => TYPES[name.split(".").pop()!.toLowerCase()] ?? (TEXT_FILE.test(name) ? "text/plain" : "application/octet-stream");

/** A computer folder of this chat (the only one when not named). */
function folderOf(ctx: ToolContext, name?: string): ComputerFolder {
  const all = ctx.scope.folders ?? [];
  if (!all.length) throw new Error("No folder of the computer is open in this chat: the user adds one with the Folders button (top of the viewer).");
  const f = name ? all.find((x) => x.name === name) : all.length === 1 ? all[0] : undefined;
  if (!f) throw new Error(name ? `No folder "${name}" (open: ${all.map((x) => `"${x.name}"`).join(", ")}).` : `Several folders are open: give folder (${all.map((x) => `"${x.name}"`).join(", ")}).`);
  if (f.access !== "granted") throw new Error(`The browser needs the user's permission to the folder "${f.name}" again: they click "Allow" next to it in Folders, then ask you again.`);
  return f;
}

type Source = { name: string; data: Uint8Array; type: string; fileId?: string; where: string };

const source = z.object({
  file_id: z.string().optional().describe("A file attached in the chat (or made by you)."),
  folder: z.string().optional().describe("A computer folder of this chat (default: the only one)."),
  path: z.string().optional().describe("A file's path inside the folder (\"/\" separated)."),
});

/** The bytes of an attached file or of a computer file. */
async function readSource(ctx: ToolContext, a: z.infer<typeof source>): Promise<Source> {
  if (a.file_id) {
    const { ref, data } = await readStoredFile(a.file_id.replace(/^file:/, ""));
    return { name: ref.name, data, type: ref.type, fileId: ref.id, where: `file ${ref.id} "${ref.name}"` };
  }
  if (!a.path) throw new Error("Give file_id (an attached file) or path (a file of a computer folder).");
  const f = folderOf(ctx, a.folder);
  const path = safePath(a.path);
  ctx.status(`Reading ${path}…`);
  const r = (await ctx.browser("computer.read", { folder: f.name, path, max: MAX_BYTES })) as { size: number; text?: string; base64?: string };
  const data = r.text !== undefined ? new TextEncoder().encode(r.text) : Uint8Array.from(Buffer.from(r.base64 ?? "", "base64"));
  return { name: path.split("/").pop()!, data, type: typeOf(path), where: `"${f.name}/${path}"` };
}

/** A computer file kept as a file of the app too (the other tools take file ids). */
const asStored = async (s: Source) => s.fileId ?? (s.fileId = (await saveFile(s.data, s.name, s.type)).id);

export const listFiles = tool({
  name: "list_files",
  description: "The files and sub-folders of a computer folder the user opened in this chat (or of a folder inside it): paths, sizes, dates. Depth 2 by default; look deeper where needed.",
  args: z.object({ folder: z.string().optional(), path: z.string().optional().describe("A sub-folder (default: the folder itself)."), depth: z.number().int().min(1).max(8).optional(), pattern: z.string().optional().describe("Only paths containing this (case-insensitive), e.g. .xlsx or budget.") }),
  async run(a, ctx) {
    const f = folderOf(ctx, a.folder);
    const r = (await ctx.browser("computer.list", { folder: f.name, path: a.path ? safePath(a.path) : "", depth: a.depth ?? 2, pattern: a.pattern })) as { entries: { path: string; size?: number; modified?: number; dir?: boolean }[]; more: number };
    const size = (n?: number) => (n === undefined ? "" : n > 1e6 ? ` ${(n / 1e6).toFixed(1)} MB` : n > 1e3 ? ` ${Math.round(n / 1e3)} kB` : ` ${n} B`);
    const lines = r.entries.map((e) => (e.dir ? `${e.path}/` : `${e.path}${size(e.size)}${e.modified ? ` ${new Date(e.modified).toISOString().slice(0, 10)}` : ""}`));
    return `Folder "${f.name}"${a.path ? `/${a.path}` : ""}: ${r.entries.length} entries${r.more ? ` (${r.more} more: narrow with path or pattern)` : ""}.\n${lines.join("\n") || "(empty)"}`;
  },
});

export const readFile = tool({
  name: "read_file",
  description:
    "Read a file attached in the chat (file_id) or of a computer folder (folder, path): text files (markdown, JSON, CSV, code…) as they are, by parts; PDF, Word, PowerPoint and Excel as markdown (Excel: every sheet as a table; to CHANGE an Excel file use open_file as workbook); pictures as pictures; `pages` gives pictures of a PDF's pages (to see charts and layouts). A computer file read here gets a file id usable by the other tools (read_powerpoint, import…).",
  args: source.extend({ part: z.number().int().min(1).optional().describe("Which part of a long text (default 1)."), pages: z.array(z.number().int().min(1)).max(6).optional().describe("A PDF's pages as pictures (1-based).") }),
  async run(a, ctx) {
    const s = await readSource(ctx, a);
    if (IMAGE_FILE.test(s.name) && !/\.svg$/i.test(s.name)) return { text: `${s.where}: a picture (${s.data.byteLength} bytes).`, images: [{ mediaType: s.type, data: base64(s.data) }] };
    if (a.pages?.length) {
      if (!/\.pdf$/i.test(s.name)) throw new Error("pages: for a PDF only (read a PowerPoint's slides as pictures with read_powerpoint and its file id).");
      ctx.status("Drawing the pages…");
      const pics = await renderPdf(s.data, a.pages, 1100);
      return { text: `${s.where}: pages ${a.pages.join(", ")}.`, images: pics.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
    }
    const text = TEXT_FILE.test(s.name) ? new TextDecoder().decode(s.data).replace(/^\uFEFF/, "") : await toMarkdown(s.name, s.data).catch((e) => { throw new Error(`${s.where} cannot be read as text (${e instanceof Error ? e.message : e}).`); });
    const id = TEXT_FILE.test(s.name) ? undefined : await asStored(s);
    const parts = Math.max(1, Math.ceil(text.length / PART));
    const part = Math.min(a.part ?? 1, parts);
    const head = `${s.where}${id && !a.file_id ? ` (now file ${id})` : ""}: ${text.length.toLocaleString("en")} characters${parts > 1 ? `, part ${part} of ${parts}` : ""}${/\.(xlsx|xlsm)$/i.test(s.name) ? " — to change it: open_file as workbook" : ""}.`;
    return `${head}\n\n${text.slice((part - 1) * PART, part * PART) || "(empty)"}`;
  },
});

const document = z.object({ kind: z.enum(["workbook", "presentation", "analysis", "report"]), id: z.number().int() }).describe("A document of the app, as its file: workbook (.xlsx as changed), presentation (.pptx), analysis (.xlsx connected to Power BI), Builder report (.pbix).");

/** A document of the app as its file (it must be the user's). */
async function documentFile(ctx: ToolContext, d: z.infer<typeof document>) {
  if (!row(`SELECT 1 FROM ${d.kind} WHERE id = ? AND owner_id = ?`, d.id, ctx.userId)) throw new Error(`No ${d.kind} ${d.id} of the user's.`);
  ctx.status("Making the file…");
  return attachmentData(d);
}

export const writeFile = tool({
  name: "write_file",
  description:
    "Write a file in a computer folder the user opened: a text file (markdown, JSON, CSV, code…) from `text`, or a document of the app as its file (`document`: a workbook you changed — written back over the .xlsx it came from —, a presentation as .pptx, an analysis as .xlsx, a Builder report as .pbix), or an attached file (`file_id`). Sub-folders are made. An existing file is replaced: say so and be sure it is wanted.",
  args: z.object({ folder: z.string().optional(), path: z.string(), text: z.string().optional(), document: document.optional(), file_id: z.string().optional() }),
  changes: true,
  async run(a, ctx) {
    const f = folderOf(ctx, a.folder);
    const path = safePath(a.path);
    const given = [a.text !== undefined, !!a.document, !!a.file_id].filter(Boolean).length;
    if (given !== 1) throw new Error("Give one of text, document or file_id.");
    let payload: { text?: string; base64?: string };
    if (a.text !== undefined) {
      if (!TEXT_FILE.test(path)) throw new Error(`${path} is not a text file: write a document (an Excel file from a workbook: open_file as workbook, edit_excel, then document {kind: workbook}).`);
      payload = { text: a.text };
    } else if (a.document) payload = { base64: base64((await documentFile(ctx, a.document)).data) };
    else payload = { base64: base64((await readStoredFile(a.file_id!.replace(/^file:/, ""))).data) };
    ctx.status(`Writing ${path}…`);
    const r = (await ctx.browser("computer.write", { folder: f.name, path, ...payload })) as { replaced: boolean; size: number };
    ctx.effect("computer", { folder: f.name, path });
    return `${r.replaced ? "Replaced" : "Written"}: "${f.name}/${path}" (${r.size.toLocaleString("en")} bytes).`;
  },
});

export const openFile = tool({
  name: "open_file",
  description:
    "Take a file (attached, or of a computer folder) into the app to work on it with the screens' tools: `as: workbook` — an Excel file to change itself (data, formulas, sheets, formats: excel_outline / read_excel / edit_excel; then write_file with document {kind: workbook} to save it back, or attach_file); `as: analysis` — an Excel / CSV sheet as a raw source of an analysis (a SQL table raw_<source id>, in a new analysis or analysis_id); `as: report` — a .pbix as a Builder report (report_outline, write_report_files, preview_report).",
  args: source.extend({ as: z.enum(["workbook", "analysis", "report"]), title: z.string().max(150).optional(), sheet: z.string().optional(), analysis_id: z.number().int().optional() }),
  changes: true,
  async run(a, ctx) {
    const s = await readSource(ctx, a);
    const title = a.title ?? s.name.replace(/\.\w+$/, "");
    if (a.as === "workbook") {
      if (!/\.(xlsx|xlsm)$/i.test(s.name)) throw new Error(`${s.where} is not an Excel workbook (.xlsx): read it with read_file, or import a CSV as analysis.`);
      const id = await createWorkbook(title, ctx.userId, s.data);
      adoptItem(ctx, { kind: "workbook", id });
      const back = a.path ? ` Save it back with write_file path "${a.path}"${a.folder ? ` folder "${a.folder}"` : ""} document {kind: "workbook", id: ${id}}.` : "";
      return `Workbook ${id} made from ${s.where}: change it with edit_excel (workbook_id ${id}).${back}\n${outlineBook(await loadBook(id))}`;
    }
    if (a.as === "report") {
      if (!/\.pbix$/i.test(s.name)) throw new Error(`${s.where} is not a .pbix.`);
      ctx.status("Reading the report…");
      const id = await serverReportFromPbix(s.data, title, ctx.status);
      adoptItem(ctx, { kind: "report", id });
      return `Builder report ${id} made from ${s.where}: report_outline (report_id ${id}), change it, preview_report, then write_file / attach_file with document {kind: "report", id: ${id}}.`;
    }
    if (!/\.(xlsx|xlsm|csv|tsv)$/i.test(s.name)) throw new Error(`${s.where} is not an Excel or CSV file.`);
    let analysisId = a.analysis_id;
    if (analysisId && !ctx.writable.some((w) => "kind" in w && w.kind === "analysis" && Number(w.id) === analysisId)) throw new Error(`Analysis ${analysisId} cannot be changed in this conversation.`);
    if (!analysisId) {
      analysisId = row<{ id: number }>("INSERT INTO analysis (title, owner_id) VALUES (?, ?) RETURNING id", title, ctx.userId)!.id;
      adoptItem(ctx, { kind: "analysis", id: analysisId });
    }
    const sourceId = await importSource(analysisId, await asStored(s), a.sheet);
    const r = row<{ raw_table: string; row_count: number; columns: string }>("SELECT raw_table, row_count, columns FROM source WHERE id = ?", sourceId)!;
    ctx.effect("analysis", { ids: [analysisId] });
    return `Analysis ${analysisId}: source ${sourceId} = table ${r.raw_table} (${r.row_count} rows; columns ${r.columns}). SELECT from it, or make analysis tables on it (analysis_table with source_id ${sourceId}…), then show_tab kind analysis.`;
  },
});

export const attachFile = tool({
  name: "attach_file",
  description: "Send a file with your answer, to download: a document of the app as its file (`document`), a file of a computer folder (folder, path), an attached file (file_id), or a text file you write (`name` + `text`: markdown, CSV, JSON…).",
  args: source.extend({ document: document.optional(), name: z.string().max(150).optional(), text: z.string().optional() }),
  async run(a, ctx) {
    let ref: FileRef;
    if (a.document) {
      const d = await documentFile(ctx, a.document);
      ref = await saveFile(d.data, d.name, d.type);
    } else if (a.text !== undefined) {
      const name = a.name?.trim();
      if (!name || !TEXT_FILE.test(name)) throw new Error("A text file needs a name with its extension (report.md, data.csv…).");
      ref = await saveFile(new TextEncoder().encode(a.text), name, typeOf(name));
    } else {
      const s = await readSource(ctx, a);
      ref = await saveFile(s.data, s.name, s.type);
    }
    ctx.effect("file", ref);
    return `"${ref.name}" (file ${ref.id}, ${ref.size.toLocaleString("en")} bytes) is attached to your answer: the user downloads it there (show_tab kind file shows it).`;
  },
});

export const FILE_TOOLS = [listFiles, readFile, writeFile, openFile, attachFile];
