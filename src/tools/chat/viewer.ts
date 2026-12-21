/**
 * The general chat's viewer, next to the conversation: the assistant opens a tab to show what it talks about (a
 * report, a pivot of a model, a document, a workbook, a file…), changes what a tab shows, or closes tabs. The tabs
 * the browser had when the message was sent come with it (scope.viewer); each change is kept with the conversation
 * and sent to the screen.
 */
import { z } from "zod";
import type { ViewTab, Viewer } from "@shared/tabs";
import { TAB_KINDS, tabLine } from "@shared/tabs";
import { row, run } from "@server/db";
import { fileInfo } from "@server/files";
import { dax, rowsText } from "@server/pbi/dax";
import { datasetOf } from "../db/items";
import { tool, type ToolContext } from "../tool";

/** The viewer as this turn has it (the browser's at the start of the turn, then the assistant's changes). */
export function viewerOf(ctx: ToolContext): Viewer {
  const s = ctx.conversation.scratch;
  if (!s.viewer) s.viewer = structuredClone(ctx.scope.viewer ?? { tabs: [] });
  return s.viewer as Viewer;
}

/** Kept with the conversation, and shown on the screen. */
function saveViewer(ctx: ToolContext, v: Viewer) {
  run("UPDATE conversation SET tabs = ? WHERE id = ?", JSON.stringify(v), ctx.conversation.id);
  ctx.effect("viewer", { conversation: ctx.conversation.id, ...v });
}

export const viewerText = (v: Viewer) => (v.tabs.length ? v.tabs.map((t) => tabLine(t, t.id === v.active)).join("\n") : "(no tab open)");

const visible = (table: string, id: number, userId: number, shared: boolean) => !!row(`SELECT 1 FROM ${table} WHERE id = ? AND (${shared ? "public = 1 OR " : ""}owner_id = ?)`, id, userId);
const nameOf = (table: string, id: number) => row<{ n: string }>(`SELECT ${table === "presentation" || table === "analysis" ? "title" : "name"} AS n FROM ${table} WHERE id = ?`, id)?.n;

/** A DAX result's column as shown: `'Date'[Year]` → Year, `[Sales]` → Sales. */
export const shortColumn = (key: string) => key.replace(/^.*\[(.+)\]$/, "$1");

export const showTab = tool({
  name: "show_tab",
  description:
    "Show something in the viewer next to the chat, in a new tab (or in the tab `tab_id`, replacing what it shows), and bring it to the front. Kinds: report (report_id, page: the live Power BI page), table (dataset_id + dax: a DAX query's result as a table, pivoted with pivot_rows / pivot_columns / pivot_values like an Excel pivot table — the values summed), document (resource_id: the document as markdown), workbook (workbook_id, sheet), presentation (presentation_id: its slides), analysis (analysis_id: its computed tables), file (file_id: a file attached in the chat or made by you: pictures, PDF, text, Excel…), folder (folder [+ path]: a folder of the user's computer, browsable), folder_file (folder + path: one of its files), markdown (markdown: a note, a summary, a draft you write for the user). Show what helps the user see your answer; one tab per thing, reuse a tab rather than piling them up.",
  args: z.object({
    kind: z.enum(TAB_KINDS),
    title: z.string().trim().max(80).optional().describe("The tab's name (default: the item's)."),
    tab_id: z.string().optional().describe("A tab to show this in instead (its id in the viewer list)."),
    report_id: z.number().int().optional(),
    page: z.string().optional(),
    dataset_id: z.number().int().optional(),
    dax: z.string().optional().describe("A DAX query (EVALUATE …) for kind table: the rows to show (or to pivot)."),
    pivot_rows: z.array(z.string()).max(4).optional().describe("Columns of the result put in rows (short names: Year, not 'Date'[Year])."),
    pivot_columns: z.string().optional().describe("A column of the result whose values become the headers."),
    pivot_values: z.array(z.string()).max(6).optional().describe("Columns of the result summed in the cells."),
    resource_id: z.number().int().optional(),
    workbook_id: z.number().int().optional(),
    sheet: z.string().optional(),
    presentation_id: z.number().int().optional(),
    analysis_id: z.number().int().optional(),
    file_id: z.string().optional(),
    folder: z.string().optional(),
    path: z.string().optional(),
    markdown: z.string().max(60_000).optional(),
  }),
  async run(a, ctx) {
    const need = <T>(v: T | undefined, what: string): T => {
      if (v === undefined || v === null || v === "") throw new Error(`kind ${a.kind} needs ${what}.`);
      return v;
    };
    const tab: ViewTab = { id: a.tab_id ?? `t${Date.now().toString(36)}${Math.random().toString(36).slice(2, 5)}`, kind: a.kind, title: a.title ?? "" };
    let note = "";
    switch (a.kind) {
      case "report": {
        const id = need(a.report_id, "report_id");
        if (!visible("report", id, ctx.userId, true)) throw new Error(`No report ${id} (SELECT id, name FROM report).`);
        Object.assign(tab, { ref: id, page: a.page, title: tab.title || nameOf("report", id) || `Report ${id}` });
        break;
      }
      case "table": {
        const d = datasetOf(ctx, a.dataset_id);
        const query = need(a.dax, "dax");
        ctx.status("Running the query…");
        const result = await dax(d.ref, query);
        const columns = Object.keys(result[0] ?? {}).map(shortColumn);
        const wanted = [...(a.pivot_rows ?? []), ...(a.pivot_columns ? [a.pivot_columns] : []), ...(a.pivot_values ?? [])];
        const missing = wanted.filter((c) => !columns.includes(c));
        if (result.length && missing.length) throw new Error(`Not columns of the result: ${missing.join(", ")} (its columns: ${columns.join(", ")}).`);
        if ((a.pivot_rows?.length || a.pivot_columns) && !a.pivot_values?.length) throw new Error("A pivot needs pivot_values (the columns summed).");
        Object.assign(tab, { ref: d.id, dax: query, pivot: a.pivot_values?.length ? { rows: a.pivot_rows ?? [], columns: a.pivot_columns, values: a.pivot_values } : undefined, title: tab.title || "Table" });
        note = `\nIts rows (${result.length}${result.truncated ? "+" : ""}):\n${rowsText(result, 20)}`;
        break;
      }
      case "document": {
        const id = need(a.resource_id, "resource_id");
        if (!visible("resource", id, ctx.userId, true)) throw new Error(`No document ${id}.`);
        Object.assign(tab, { ref: id, title: tab.title || nameOf("resource", id) || `Document ${id}` });
        break;
      }
      case "workbook":
      case "presentation":
      case "analysis": {
        const id = need(a.kind === "workbook" ? a.workbook_id : a.kind === "presentation" ? a.presentation_id : a.analysis_id, `${a.kind}_id`);
        if (!visible(a.kind, id, ctx.userId, false)) throw new Error(`No ${a.kind} ${id} of the user's.`);
        Object.assign(tab, { ref: id, sheet: a.kind === "workbook" ? a.sheet : undefined, title: tab.title || nameOf(a.kind, id) || `${a.kind} ${id}` });
        break;
      }
      case "file": {
        const f = await fileInfo(need(a.file_id, "file_id").replace(/^file:/, ""));
        if (!f) throw new Error(`No file ${a.file_id}.`);
        Object.assign(tab, { file: f, title: tab.title || f.name });
        break;
      }
      case "folder":
      case "folder_file": {
        const folder = need(a.folder, "folder");
        if (!(ctx.scope.folders ?? []).some((f) => f.name === folder)) throw new Error(`No computer folder "${folder}" in this chat (${(ctx.scope.folders ?? []).map((f) => `"${f.name}"`).join(", ") || "none: the user adds one with Folders"}).`);
        const path = a.kind === "folder_file" ? need(a.path, "path") : a.path;
        Object.assign(tab, { folder, path, title: tab.title || (path ? path.split("/").pop() : folder) });
        break;
      }
      case "markdown":
        Object.assign(tab, { markdown: need(a.markdown, "markdown"), title: tab.title || "Note" });
        break;
    }
    const v = viewerOf(ctx);
    const at = v.tabs.findIndex((t) => t.id === tab.id);
    if (a.tab_id && at < 0) throw new Error(`No tab ${a.tab_id} in the viewer:\n${viewerText(v)}`);
    at >= 0 ? (v.tabs[at] = tab) : v.tabs.push(tab);
    v.active = tab.id;
    saveViewer(ctx, v);
    return `Shown in tab ${tab.id} "${tab.title}".${note}\nViewer:\n${viewerText(v)}`;
  },
});

export const closeTabs = tool({
  name: "close_tabs",
  description: "Close tabs of the viewer (their ids), or bring one to the front (show). Close what is no longer useful when the subject changes.",
  args: z.object({ close: z.array(z.string()).max(30).optional(), show: z.string().optional().describe("A tab to bring to the front.") }),
  async run(a, ctx) {
    const v = viewerOf(ctx);
    const unknown = [...(a.close ?? []), ...(a.show ? [a.show] : [])].filter((id) => !v.tabs.some((t) => t.id === id));
    if (unknown.length) throw new Error(`No tab ${unknown.join(", ")}:\n${viewerText(v)}`);
    v.tabs = v.tabs.filter((t) => !a.close?.includes(t.id));
    if (a.show) v.active = a.show;
    if (!v.tabs.some((t) => t.id === v.active)) v.active = v.tabs.at(-1)?.id;
    saveViewer(ctx, v);
    return `Viewer:\n${viewerText(v)}`;
  },
});

export const VIEWER_TOOLS = [showTab, closeTabs];
