/**
 * Files between a Teams chat and the assistant's folder: one sent in the chat saved there (then worked on like any file
 * of a project), and a document of the folder attached to the answer as its Office or Power BI file.
 */
import { z } from "zod";
import { existsSync } from "node:fs";
import { mkdir, writeFile } from "node:fs/promises";
import { capabilityOf } from "@server/teams/documents";
import { teamsApi } from "@server/teams/api";
import { inProject, freeName, resolvePath } from "@server/projects";
import { createDocument, documentFiles, documentPath } from "@server/projects/documents";
import { outlineBook, loadBook } from "@server/workbook/engine";
import { tool } from "../tool";
import { changing } from "../files/common";
import { chatOf } from "./teams";

export const importMessageFile = tool({
  name: "import_message_file",
  description:
    "Save a file sent in the chat in your folder, to work on it whole: an Excel / CSV file (query_files computes on all its rows; edit_excel changes it), a PowerPoint (read_powerpoint), a .pbix (also made into a .Report folder: report_outline, write_report_files, add_report_visuals). Then attach_document sends the result back.",
  args: z.object({ message_id: z.string(), filename: z.string().optional() }),
  changes: true,
  async run(a, ctx) {
    const api = teamsApi();
    if (!api.attachment) throw new Error("Teams attachments are unavailable.");
    const file = await api.attachment(chatOf(ctx), a.message_id, a.filename, /\.(xlsx|xlsm|csv|pbix|pptx|docx|pdf|txt|md|json)$/i);
    const path = await freeName(ctx.project, `attachments/${file.name.replace(/[\\/:*?"<>|]/g, "_")}`);
    await changing(ctx, `Received ${file.name}`, [path], async () => (await mkdir(resolvePath(ctx.project, "attachments"), { recursive: true }), await writeFile(resolvePath(ctx.project, path), file.data)));
    if (/\.pbix$/i.test(path)) {
      ctx.status("Reading the report…");
      const d = { type: "builder" as const, name: file.name.replace(/\.pbix$/i, ""), from: path };
      const folder = await documentPath(ctx.project, d);
      await changing(ctx, `New ${folder}`, documentFiles(d, folder), () => createDocument(ctx.project, d, folder));
      return `Saved: ${path}, and made into the report folder ${folder}: report_outline, change it, preview_report, then attach_document with this folder.`;
    }
    if (/\.xlsx$/i.test(path)) return `Saved: ${path}.\n${outlineBook(await loadBook(resolvePath(ctx.project, path)))}`;
    return `Saved: ${path}.`;
  },
});

export const attachDocument = tool({
  name: "attach_document",
  description: "Attach a document of your folder to your answer, as it is now: a presentation (-presenter.md) goes as .pptx, an analysis (.mdx) as .xlsx (tables connected to Power BI), a report folder (.Report) as .pbix, any other file as it is. A file is sent only with the answer that calls this.",
  args: z.object({ path: z.string() }),
  changes: true,
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    if (!path || !existsSync(resolvePath(ctx.project, path))) throw new Error(`No file ${a.path} in your folder.`);
    const needs = capabilityOf(path);
    if (needs && !((ctx.conversation.scratch.capabilities ?? {}) as Record<string, boolean>)[needs]) throw new Error(`The ${needs} capability is off for this assistant.`);
    ctx.effect("attachment", { projectId: ctx.project.id, path });
    return `${path} will be attached to this answer.`;
  },
});
