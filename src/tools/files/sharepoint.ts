/**
 * A SharePoint or OneDrive file given by its link, taken as if the user had attached it: copied in attachments/ with
 * their own access (Graph), then read like any file of the project. The file in SharePoint is never changed. Not in
 * Teams: other people there would reach, by a link, what only the assistant's owner may open.
 */
import { existsSync } from "node:fs";
import { mkdir, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { z } from "zod";
import { childrenOf, contentOf, itemOf, type DriveItem } from "@server/library/resources";
import { freeName, inProject, resolvePath } from "@server/projects";
import { loadBook, outlineBook } from "@server/workbook/engine";
import { tool } from "../tool";
import { changing } from "./common";
import { readFile } from "./files";

const MAX = 200 * 1024 * 1024;
const size = (n = 0) => (n > 1e6 ? `${(n / 1e6).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1e3))} kB`);

export const openSharePoint = tool({
  name: "open_sharepoint_link",
  description:
    "Open a SharePoint, OneDrive or Teams file link the user gives, with their Microsoft access: the file is copied in the project (attachments/, or `folder`) and its content returned, like an attached file (then work on the copy with the file, Excel, PowerPoint tools). A folder's link gives its list; `file` opens one of them (a path in it: Budget/2026.xlsx). The original in SharePoint is not changed.",
  args: z.object({
    url: z.string().url(),
    file: z.string().optional().describe("In a folder's link: the file or sub-folder to open."),
    folder: z.string().optional().describe("Where to copy it in the project (default: attachments)."),
  }),
  changes: true,
  async run(a, ctx) {
    ctx.status("Opening the SharePoint link…");
    let item = await itemOf(a.url);
    const drive = item.parentReference?.driveId;
    if (!drive) throw new Error("This link is not a file or a folder of SharePoint or OneDrive.");
    for (const name of (a.file ?? "").split("/").filter(Boolean)) {
      if (!item.folder) throw new Error(`${item.name} is a file, not a folder: leave \`file\` out.`);
      const all: DriveItem[] = await childrenOf(drive, item.id);
      const found = all.find((c) => c.name.toLowerCase() === name.toLowerCase());
      if (!found) throw new Error(`No "${name}" in ${item.name}. There: ${all.slice(0, 60).map((c) => c.name).join(", ") || "nothing"}.`);
      item = found;
    }
    if (item.folder) {
      const all = await childrenOf(drive, item.id);
      return `Folder "${item.name}", ${all.length} entries (open one with \`file\`):\n${all.slice(0, 300).map((c) => (c.folder ? `${c.name}/` : `${c.name} ${size(c.size)}${c.lastModifiedDateTime ? ` ${c.lastModifiedDateTime.slice(0, 10)}` : ""}`)).join("\n") || "(empty)"}`;
    }
    if (/\.aspx$/i.test(item.name)) throw new Error("This is a SharePoint page, not a file: give the link of a document.");
    if ((item.size ?? 0) > MAX) throw new Error(`${item.name} is too big to be copied here (${size(item.size)}).`);
    const folder = a.folder === undefined ? "attachments" : inProject(ctx.project, a.folder);
    // The same version opened again in this conversation: its copy, not a second one.
    const copies = (ctx.conversation.scratch.sharepoint ??= {}) as Record<string, string>;
    const key = `${drive}/${item.id}/${item.lastModifiedDateTime}/${folder}`;
    let path = copies[key];
    const known = !!path && existsSync(resolvePath(ctx.project, path));
    if (!known) {
      const data = await contentOf(drive, item.id);
      path = await freeName(ctx.project, [folder, item.name.replace(/[\\/:*?"<>|]/g, "_")].filter(Boolean).join("/"));
      const abs = resolvePath(ctx.project, path);
      await changing(ctx, `Copied ${item.name} from SharePoint`, [path], async () => (await mkdir(dirname(abs), { recursive: true }), await writeFile(abs, data)));
      copies[key] = path;
    }
    const said = `${known ? "Already copied in the project" : "Copied in the project"}: ${path} (${size(item.size)}${item.lastModifiedDateTime ? `, changed ${item.lastModifiedDateTime.slice(0, 10)}` : ""}).`;
    try {
      if (/\.xlsx$/i.test(path)) return `${said}\n${outlineBook(await loadBook(resolvePath(ctx.project, path)))}`;
      const read = await readFile.run(readFile.args.parse({ path }), ctx);
      return typeof read === "string" ? `${said}\n${read}` : { ...read, text: `${said}\n${read.text}` };
    } catch (e) {
      // A .pbix, an archive…: there, to be worked on with another tool.
      return `${said}\nNot read as text: ${e instanceof Error ? e.message : e}`;
    }
  },
});
