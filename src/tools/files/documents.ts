/** The app's documents as files of the project: made new, or exported to PowerPoint, PDF, Excel, Power BI. */
import { z } from "zod";
import { baseName, folderOf, kindOf, NEW_KINDS } from "@shared/files";
import { inProject } from "@server/projects";
import { projectDeck } from "@server/presenter/deck";
import { createDocument, deckViewProblems, documentFiles, documentPath, exportTo, type ExportFormat } from "@server/projects/documents";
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
  description: "Make the file of a document, in the project: a presentation as .pptx (native, editable; its Power BI views are live through Power BI's PowerPoint add-in — one report page per slide, the part shown cut as on the slide; or views: pictures for people without Power BI). It refuses slides that explain a report badly (a part too large to be read, a visual not on the page) and says what to fix or .pdf; an analysis (.mdx) as .xlsx whose Power BI tables are formulas connected to the model; a report folder as .pbix.",
  args: z.object({ path: z.string(), format: z.enum(["pptx", "pdf", "xlsx", "pbix"]).optional(), views: z.enum(["live", "pictures"]).optional(), to: z.string().optional().describe("The file to write (default: next to the document).") }),
  changes: true,
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    const format = (a.format ?? (/-presenter\.md$/i.test(path) ? "pptx" : /\.mdx$/i.test(path) ? "xlsx" : "pbix")) as ExportFormat;
    const target = a.to ? inProject(ctx.project, a.to) : [folderOf(path), `${baseName(path)}.${format}`].filter(Boolean).join("/");
    if (kindOf(path) === "presenter") {
      const problems = await deckViewProblems(await projectDeck(ctx.project, path));
      if (problems.length) throw new Error(`Nothing was made. To fix first: ${problems.slice(0, 12).join(" | ")}${problems.length > 12 ? ` (+${problems.length - 12})` : ""}`);
    }
    ctx.status("Making the file…");
    const { value: { warnings } } = await changing(ctx, `Export ${target}`, [target], () => exportTo(ctx.project, path, format, target, a.views));
    return `Made: ${target}.${warnings.length ? ` To tell the user: ${warnings.join("; ")}.` : ""}`;
  },
});
