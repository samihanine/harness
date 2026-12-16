/** A new Builder report: blank (one page) and live-connected to a semantic model of the library; then built in SQL. */
import { z } from "zod";
import { createBlankReport } from "@server/library/builder";
import { tool } from "../tool";
import { adoptItem } from "./sql";

export const createReport = tool({
  name: "create_report",
  description: "Create a Builder report (a .pbix of your own, imported into Power BI) live-connected to a semantic model of the library (dataset.id), with one empty page. It becomes this conversation's report: build it with sql (page, visual, visual_field, visual_property… rows).",
  args: z.object({ name: z.string().trim().min(1).max(120), dataset_id: z.number().int() }),
  changes: true,
  async run(a, ctx) {
    if (ctx.item && ctx.conversation.screen !== "teams") throw new Error(`This conversation already works on ${ctx.item.kind} ${ctx.item.id}: a new report is made in a new conversation.`);
    const id = await createBlankReport(a.dataset_id, a.name, { status: ctx.status });
    adoptItem(ctx, { kind: "report", id });
    return `Report ${id} "${a.name}" created (one page; its model: dataset ${a.dataset_id}). Build it with sql.`;
  },
});
