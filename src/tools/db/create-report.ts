/** A new Builder report: a folder of PBIR files (one blank page) live-connected to a semantic model of the library. */
import { z } from "zod";
import { createServerReport, folderFiles, folderReport, previewReport } from "@server/folders/report";
import { tool } from "../tool";
import { adoptItem } from "./sql";

export const createReport = tool({
  name: "create_report",
  description:
    "Create a Builder report — a folder of Power BI (PBIR) files with one empty page — live-connected to a semantic model of the library (dataset.id). It becomes this conversation's report: build it with add_report_visuals / write_report_files, look at it with preview_report.",
  args: z.object({ name: z.string().trim().min(1).max(120), dataset_id: z.number().int() }),
  changes: true,
  async run(a, ctx) {
    if (ctx.item && ctx.conversation.screen !== "teams") throw new Error(`This conversation already works on ${ctx.item.kind} ${ctx.item.id}: a new report is made in a new conversation.`);
    ctx.status("Making the report's folder…");
    const id = await createServerReport(a.name, { datasetId: a.dataset_id });
    adoptItem(ctx, { kind: "report", id });
    // Shown in Power BI meanwhile (the first picture is then quick).
    void folderFiles(folderReport(id)!).then((files) => previewReport(id, files)).catch(() => undefined);
    return `Report ${id} "${a.name}" created (one empty page; its model: dataset ${a.dataset_id}). report_outline gives its page.`;
  },
});
