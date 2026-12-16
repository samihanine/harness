/** Runs a DAX query on a semantic model of the library (limits of Settings › Power BI: rows, time). */
import { z } from "zod";
import { dax, rowsText } from "@server/pbi/dax";
import { datasetOf } from "../db/items";
import { tool } from "../tool";

export const runDax = tool({
  name: "run_dax",
  description:
    "Run a DAX query (EVALUATE …, DEFINE allowed: try a new measure with DEFINE MEASURE) on a semantic model to get figures, check values or explore the data. Prefer SUMMARIZECOLUMNS / aggregations to whole tables; rows are cut at the app's limit. Exact names only: read them in model_column / measure first (sql).",
  args: z.object({
    query: z.string().describe("A DAX query starting with EVALUATE or DEFINE."),
    dataset_id: z.number().int().optional().describe("dataset.id (default: the conversation's only model)."),
    rows: z.number().int().min(1).max(500).optional().describe("Rows shown (default 80)."),
    full: z.boolean().optional().describe("Long text cells in full (up to 12,000 characters each)."),
  }),
  async run(a, ctx) {
    const d = datasetOf(ctx, a.dataset_id);
    const r = await dax(d.ref, a.query);
    return `Model ${d.id} "${d.name}":\n${rowsText(r, a.rows ?? 80, a.full ? 12_000 : 120)}`;
  },
});
