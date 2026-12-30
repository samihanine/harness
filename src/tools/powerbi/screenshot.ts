/**
 * A picture of a report page as it is drawn in Power BI (a headless browser on the server: no screen sharing): a
 * trainer file as the user sees it now, a report folder of the project (once its last change is shown in Power BI), or
 * any page / visual of a library report with filters.
 */
import { z } from "zod";
import { captureReport, forgetReport } from "@server/capture/browser";
import { previewReport, reportOfFolder } from "@server/folders/report";
import { reportRef } from "@server/library/reports";
import { inProject, resolvePath } from "@server/projects";
import { readTrainer, trainerFilters, trainerReport } from "@server/trainer/view";
import { kindOf } from "@shared/files";
import { pbiFilters, type ViewFilter } from "@shared/links";
import { viewerOf } from "../files/viewer";
import { folderAt } from "../folder/report-files";
import { reportOf } from "../db/items";
import { base64, tool, type ToolContext } from "../tool";
import { viewFilter } from "./view-filter";

/** Which report: a trainer file or a report folder of the project, or a report of the library. */
export const which = { report: z.string().optional().describe("A -trainer.json file or a .Report folder of the project."), report_id: z.number().int().optional().describe("Or a report of the library (report.id).") };

/** The report asked for, ready in Power BI (a folder's last change imported); of a trainer file, what it holds. */
export async function reportFor(ctx: ToolContext, a: { report?: string; report_id?: number }) {
  if (a.report && kindOf(inProject(ctx.project, a.report)) === "trainer") {
    const path = inProject(ctx.project, a.report);
    const trainer = await readTrainer(ctx.project, path);
    return { r: await trainerReport(trainer), trainer, path };
  }
  if (a.report) {
    const { r: folder, files } = await folderAt(ctx, a.report);
    ctx.status("Showing the folder's report in Power BI…");
    const x = await previewReport(folder.id, files, ctx.status);
    if (x.imported) ctx.effect("reload", { path: folder.path });
    return { r: reportOfFolder(resolvePath(ctx.project, folder.path)) };
  }
  if (a.report_id) return { r: reportOf(ctx, a.report_id) };
  throw new Error("Give report (a file or folder of the project) or report_id (the library).");
}

/** A picture of a report (used by the tools and by Teams answers). */
export async function reportPicture(ctx: ToolContext, a: { report?: string; report_id?: number; page?: string; visual?: string; filters?: z.infer<typeof viewFilter>[] }) {
  let state: string | undefined;
  let page = a.page;
  let filters: ViewFilter[] = a.filters ?? [];
  const { r, trainer, path } = await reportFor(ctx, a);
  if (trainer && !a.page && !a.filters?.length) {
    // As on the user's screen when its tab is open, else as the file says.
    if (viewerOf(ctx).tabs.some((t) => t.path === path)) state = (await ctx.browser("report.bookmark", { file: path }).catch(() => undefined)) as string | undefined;
    if (!state) (page = trainer.page), (filters = trainerFilters(trainer));
  }
  const ref = reportRef(r);
  ctx.status("Taking a picture of the report…");
  let timer: ReturnType<typeof setTimeout> | undefined;
  const limit = new Promise<never>((_, reject) => (timer = setTimeout(() => reject(new Error("timeout")), 90_000)));
  const shot = await Promise.race([captureReport(ref, { state, page, visual: a.visual, filters: pbiFilters(filters) }), limit])
    .catch(async (e) => {
      if (e?.message !== "timeout") throw e;
      await forgetReport(ref.id);
      throw new Error("The report did not draw in 90 s: a visual's query is probably too heavy or wrong (look at the last changed visuals' fields: a drill level made active, a slow measure on a day axis). Fix it, then look again.");
    })
    .finally(() => clearTimeout(timer));
  return { r, shot, current: !!state };
}

export const getReportScreenshot = tool({
  name: "get_report_screenshot",
  description: "See a report page as a picture, as Power BI draws it: a trainer file as the user sees it now, or a page (name or display name) and optionally one visual (name or title) of a library report, with filters. To read a chart, compare with a picture, check a view. (A report folder: preview_report.)",
  args: z.object({ ...which, page: z.string().optional(), visual: z.string().optional(), filters: z.array(viewFilter).optional() }),
  async run(a, ctx) {
    const { r, shot, current } = await reportPicture(ctx, a);
    const stuck = shot.notDrawn.length ? `\nNOT DRAWN (still loading after ~20 s, or failed): ${shot.notDrawn.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ")}.` : "";
    const errors = shot.errors.length ? `\nVisual errors: ${shot.errors.join(" | ")}` : "";
    return {
      text: `Report "${r.name}", page "${shot.page.displayName}" (${shot.page.name})${a.visual ? `, visual ${a.visual}` : ""}${current ? " (the user's current view)" : ""}. Visuals drawn: ${shot.visuals.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ")}.${stuck}${errors}`,
      images: [{ mediaType: "image/png", data: base64(shot.png) }],
    };
  },
});
