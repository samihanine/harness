/** The files of the assistant's project, read from a Teams chat (when its owner allows it): never changed there. */
import { cp, mkdir } from "node:fs/promises";
import { dirname } from "node:path";
import { z } from "zod";
import { fileName } from "@shared/files";
import { row } from "@server/db";
import { freeName, projectRow, relativePath, resolvePath } from "@server/projects";
import { changing } from "../files/common";
import { listing, readFile, searchFiles } from "../files/files";
import { tool, type ToolContext } from "../tool";

/** The other chats' folders: what was made for one chat is not shown in another. */
const CHATS = /^teams(\/|$)/i;

function home(ctx: ToolContext) {
  const id = row<{ project_id: number | null }>("SELECT project_id FROM messenger WHERE id = ?", ctx.scope.teams?.messengerId ?? 0)?.project_id;
  if (!id) throw new Error("This assistant has no project.");
  return projectRow(id);
}

export const projectFiles = tool({
  name: "project_files",
  description:
    "The files of your project (your owner's: read only, for everyone in this chat): list them (path, pattern), search a text in them, read one (its text, a picture, PDF pages), or copy one into your own folder to work on it, query it or attach it.",
  args: z.object({
    action: z.enum(["list", "search", "read", "copy"]),
    path: z.string().optional().describe("list: a folder; read, copy: the file (or .Report folder to copy)."),
    pattern: z.string().optional().describe("list: *.xlsx, a part of a name; search: the text."),
    part: z.number().int().min(1).optional().describe("read: the part of a long text."),
    pages: z.array(z.number().int().min(1)).max(6).optional().describe("read: pages of a PDF, as pictures."),
  }),
  changes: true,
  async run(a, ctx) {
    const project = home(ctx);
    const there = { ...ctx, project };
    // As it is on the disk ("x/../Teams" is Teams).
    const path = relativePath(project, resolvePath(project, a.path ?? ""));
    if (CHATS.test(path)) throw new Error("The folders of the chats are not shown here.");
    if (a.action === "list") {
      const l = await listing(there, { path, pattern: a.pattern });
      const lines = l.lines.filter((x) => !CHATS.test(x));
      return lines.length ? `${lines.join("\n")}${l.more ? `\n(+${l.more} more: narrow with path or pattern)` : ""}` : "(no file)";
    }
    if (a.action === "search") {
      if (!a.pattern) throw new Error("Give the text to search (pattern).");
      const out = await searchFiles.run(searchFiles.args.parse({ query: a.pattern }), there);
      return (typeof out === "string" ? out : out.text).split("\n").filter((x) => !CHATS.test(x)).join("\n");
    }
    if (!path) throw new Error("Give the file's path.");
    if (a.action === "read") return readFile.run(readFile.args.parse({ path, part: a.part, pages: a.pages }), there);
    const target = await freeName(ctx.project, fileName(path));
    await changing(ctx, `Copied ${path}`, [target], async () => {
      await mkdir(dirname(resolvePath(ctx.project, target)), { recursive: true });
      await cp(resolvePath(project, path), resolvePath(ctx.project, target), { recursive: true });
    });
    return `Copied into your folder: ${target}.`;
  },
});
