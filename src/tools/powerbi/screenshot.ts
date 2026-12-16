/**
 * A picture of a report page as it is drawn in Power BI (a headless browser on the server: no screen sharing): the
 * user's current view (Trainer), or any page / visual of a report with filters. A Builder report is pictured once its
 * last change is written.
 */
import { z } from "zod";
import { captureReport, forgetReport } from "@server/capture/browser";
import { folderFiles, folderReport, previewReport } from "@server/folders/report";
import { pbiFilters } from "@shared/links";
import { reportOf } from "../db/items";
import { base64, tool, type ToolContext } from "../tool";

export const viewFilter = z.object({
  table: z.string(),
  column: z.string(),
  operator: z.enum(["in", "not in", "=", "<>", ">", ">=", "<", "<=", "between", "contains", "starts with"]).default("in"),
  values: z.array(z.union([z.string(), z.number(), z.boolean()])),
});

/** A picture of a report (used by the tool and by Teams answers). */
export async function reportPicture(ctx: ToolContext, a: { report_id?: number; page?: string; visual?: string; filters?: z.infer<typeof viewFilter>[] }, o: { previewed?: boolean } = {}) {
  // A Builder report: its folder's files shown in Power BI first (imported again only when they changed).
  const wanted = a.report_id ?? (ctx.item?.kind === "report" ? ctx.item.id : undefined);
  const folder = wanted ? folderReport(wanted) : undefined;
  if (folder?.kind === "pbix" && folder.folder_place && !o.previewed) {
    ctx.status("Showing the folder's report in Power BI…");
    const x = await previewReport(folder.id, await folderFiles(folder, folder.folder_place === "browser" ? ctx.browser : undefined), ctx.status);
    if (x.imported) ctx.effect("reload", { reportId: folder.id });
  }
  const r = reportOf(ctx, a.report_id);
  // The user's view: its state taken from the report on screen (Trainer, when nothing else is asked).
  const onScreen = ctx.conversation.screen === "trainer" && ctx.item?.kind === "report" && ctx.item.id === r.id;
  const state = onScreen && !a.page && !a.filters?.length ? await ctx.browser("report.bookmark").catch(() => undefined) : undefined;
  ctx.status("Taking a picture of the report…");
  let timer: ReturnType<typeof setTimeout> | undefined;
  const limit = new Promise<never>((_, reject) => (timer = setTimeout(() => reject(new Error("timeout")), 90_000)));
  const shot = await Promise.race([captureReport(r.ref, { state: (state as string | undefined) ?? undefined, page: a.page, visual: a.visual, filters: pbiFilters(a.filters ?? []) }), limit])
    .catch(async (e) => {
      if (e?.message !== "timeout") throw e;
      await forgetReport(r.ref.id);
      throw new Error("The report did not draw in 90 s: a visual's query is probably too heavy or wrong (look at the last changed visuals' fields: a drill level made active, a slow measure on a day axis). Fix it, then look again.");
    })
    .finally(() => clearTimeout(timer));
  return { r, shot, current: !!state };
}

export const getPageScreenshot = tool({
  name: "get_page_screenshot",
  description:
    "See a report page as a picture, as Power BI draws it. Without arguments on the Trainer: exactly what the user sees now. Otherwise a page (page.name or display_name) and optionally one visual (visual.name or title) of a report, with filters. Use it to check a visual change (a Builder report is pictured from its folder's files as they are), read a chart, or compare with a picture.",
  args: z.object({
    report_id: z.number().int().optional().describe("report.id (default: the conversation's report)."),
    page: z.string().optional(),
    visual: z.string().optional(),
    filters: z.array(viewFilter).optional(),
  }),
  async run(a, ctx) {
    const { r, shot, current } = await reportPicture(ctx, a);
    const stuck = shot.notDrawn.length
      ? `\nNOT DRAWN (still loading after ~20 s, or failed): ${shot.notDrawn.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ")}. Usually a field just changed on it (too many category levels active, a heavy measure, a wrong role): check its visual_field rows and fix it rather than looking again.`
      : "";
    const errors = shot.errors.length ? `\nVisual errors: ${shot.errors.join(" | ")}` : "";
    return {
      text: `Report ${r.id} "${r.name}", page "${shot.page.displayName}" (${shot.page.name})${a.visual ? `, visual ${a.visual}` : ""}${current ? " (the user's current view)" : ""}. Visuals drawn: ${shot.visuals.map((v) => `${v.type} "${v.title ?? ""}" (${v.name})`).join(", ")}.${stuck}${errors}`,
      images: [{ mediaType: "image/png", data: base64(shot.png) }],
    };
  },
});
