/** The tabs next to the chat: files of the project the user sees; the assistant opens what supports its answer. */
import { z } from "zod";
import { existsSync } from "node:fs";
import { kindOf } from "@shared/files";
import { closeTab, emptyViewer, openTab, type Viewer } from "@shared/tabs";
import { inProject, resolvePath } from "@server/projects";
import { tool, type ToolContext } from "../tool";

/** The tabs as they are now: those sent with the message, then what the assistant did since. */
export const viewerOf = (ctx: ToolContext): Viewer => (ctx.conversation.scratch.viewer ??= structuredClone(ctx.scope.viewer ?? emptyViewer));

export const viewerText = (v: Viewer) => (v.tabs.length ? v.tabs.map((t) => `- ${t.path}${t.sheet ? ` (sheet "${t.sheet}")` : ""}${t.path === v.active ? " ← shown now" : ""}`).join("\n") : "(no tab open)");

/** Opens a file of the project next to the chat. */
export function showFile(ctx: ToolContext, raw: string, sheet?: string) {
  const path = inProject(ctx.project, raw);
  if (!path || !existsSync(resolvePath(ctx.project, path))) throw new Error(`No file ${raw}.`);
  if (kindOf(path) === "folder") throw new Error(`${path} is a folder: a tab shows a file (or a .Report folder).`);
  ctx.conversation.scratch.viewer = openTab(viewerOf(ctx), { path, ...(sheet ? { sheet } : {}) });
  ctx.effect("tab", { path, sheet });
  return path;
}

export const openTabTool = tool({
  name: "open_tab",
  description: "Show files of the project next to the chat (the last one in front): a trainer report, a report folder, a presentation, a workbook (with its sheet), an analysis, a picture, a PDF, any file. Show what supports your answer; not every file you touch.",
  args: z.object({ paths: z.array(z.string()).min(1).max(6), sheet: z.string().optional().describe("An Excel file's sheet.") }),
  async run(a, ctx) {
    const shown = a.paths.map((p) => showFile(ctx, p, a.sheet));
    return `Shown: ${shown.join(", ")}.`;
  },
});

export const closeTabsTool = tool({
  name: "close_tabs",
  description: "Close tabs that are no longer useful (the files stay).",
  args: z.object({ paths: z.array(z.string()).optional(), all: z.boolean().optional() }),
  async run(a, ctx) {
    let v = viewerOf(ctx);
    const paths = a.all ? v.tabs.map((t) => t.path) : (a.paths ?? []).map((p) => inProject(ctx.project, p));
    for (const p of paths) v = closeTab(v, p);
    ctx.conversation.scratch.viewer = v;
    ctx.effect("close_tabs", paths);
    return `Open now:\n${viewerText(v)}`;
  },
});
