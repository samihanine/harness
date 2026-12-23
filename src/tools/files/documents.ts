/** The app's documents as files of the project: made new, or exported to PowerPoint, PDF, Excel, Power BI. */
import { z } from "zod";
import { baseName, folderOf, NEW_KINDS } from "@shared/files";
import { inProject } from "@server/projects";
import { createDocument, documentFiles, documentPath, exportTo, type ExportFormat } from "@server/projects/documents";
import { tool } from "../tool";
import { changing, checkDocument } from "./common";
import { showFile } from "./viewer";

export const createDocumentTool = tool({
  name: "create_document",
  description:
    "Make a document in the project and show it: trainer (a library report to look at, report_id, page), builder (a new Power BI report folder on a semantic model, dataset_id; or `from` a .pbix of the project), presenter (slides as markdown: text), excel (an empty workbook, then edit_excel), csv, analysis (.mdx page of live queries, tables and charts: text), markdown. Its file name is made from `name`.",
  args: z.object({
    type: z.enum(NEW_KINDS), name: z.string().trim().min(1).max(100), folder: z.string().optional().describe("Where in the project (default: its root)."),
    report_id: z.number().int().optional(), page: z.string().optional(), dataset_id: z.number().int().optional(), from: z.string().optional().describe("builder: a .pbix of the project."),
    text: z.string().optional().describe("The whole content (presenter, csv, analysis, markdown)."),
  }),
  changes: true,
  async run(a, ctx) {
    const d = { ...a, folder: a.folder ? inProject(ctx.project, a.folder) : undefined };
    const path = await documentPath(ctx.project, d);
    if (a.type === "builder") ctx.status("Making the report's folder…");
    await changing(ctx, `New ${path}`, documentFiles(d, path), () => createDocument(ctx.project, d, path));
    showFile(ctx, path);
    const check = await checkDocument(ctx.project, path);
    const next = { trainer: "get_report_view reads what it shows, set_report_view changes it", builder: "report_outline, then add_report_visuals / write_report_files, preview_report", presenter: "check it with get_slide_screenshot", excel: "edit_excel fills it", analysis: "check_analysis computes its queries", csv: "", markdown: "" }[a.type];
    return `Made and shown: ${path}.${next ? ` ${next}.` : ""}${check ? `\n${check}` : ""}`;
  },
});

export const exportDocumentTool = tool({
  name: "export_document",
  description: "Make the file of a document, in the project: a presentation as .pptx (native, editable; its Power BI views are live through Power BI's PowerPoint add-in — a page or one visual each, a part of a page gives one per visual — or views: pictures for people without Power BI) or .pdf; an analysis (.mdx) as .xlsx whose Power BI tables are formulas connected to the model; a report folder as .pbix.",
  args: z.object({ path: z.string(), format: z.enum(["pptx", "pdf", "xlsx", "pbix"]).optional(), views: z.enum(["live", "pictures"]).optional(), to: z.string().optional().describe("The file to write (default: next to the document).") }),
  changes: true,
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    const format = (a.format ?? (/-presenter\.md$/i.test(path) ? "pptx" : /\.mdx$/i.test(path) ? "xlsx" : "pbix")) as ExportFormat;
    const target = a.to ? inProject(ctx.project, a.to) : [folderOf(path), `${baseName(path)}.${format}`].filter(Boolean).join("/");
    ctx.status("Making the file…");
    await changing(ctx, `Export ${target}`, [target], () => exportTo(ctx.project, path, format, target, a.views));
    return `Made: ${target}.`;
  },
});
