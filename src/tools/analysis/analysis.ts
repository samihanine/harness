/**
 * The Data Scientist's tools beyond SQL: a table's computed rows (as Power BI or SQLite returns them for its columns,
 * filters and sort), and a file attached in the chat imported as a raw source (a typed SQL table raw_<source id>).
 */
import { z } from "zod";
import { row } from "@server/db";
import { tableData } from "@server/analysis/compute";
import { importFile as importSource } from "@server/analysis/sources";
import { tool, type ToolContext } from "../tool";

const analysisOf = (ctx: ToolContext, id?: number) => {
  const wanted = id ?? (ctx.item?.kind === "analysis" ? ctx.item.id : undefined);
  if (!wanted) throw new Error("No analysis here: give analysis_id.");
  if (!row("SELECT 1 FROM analysis WHERE id = ? AND owner_id = ?", wanted, ctx.userId)) throw new Error(`No analysis ${wanted}.`);
  return wanted;
};

const cell = (v: unknown) => (v === null || v === undefined ? "" : typeof v === "number" ? String(Math.round(v * 1e6) / 1e6) : String(v).replace(/\|/g, "\\|").replace(/\n/g, " "));

export const getTableData = tool({
  name: "get_table_data",
  description: "The computed rows of an analysis table (as the user sees it: its columns, filters, sort, top and total), with the query that made them. Use it after a change to check the figures, and to read the result.",
  args: z.object({ table_id: z.number().int(), rows: z.number().int().min(1).max(500).optional().describe("Rows shown (default 50)."), fresh: z.boolean().optional().describe("Compute again even if computed a moment ago.") }),
  async run(a, ctx) {
    const t = row<{ analysis_id: number }>("SELECT analysis_id FROM analysis_table WHERE id = ?", a.table_id);
    if (!t) throw new Error(`No analysis table ${a.table_id}.`);
    analysisOf(ctx, t.analysis_id);
    ctx.status("Computing the table…");
    const d = await tableData(a.table_id, a.fresh);
    const max = a.rows ?? 50;
    const head = d.columns.map((c) => c.name);
    const lines = [`| ${head.join(" | ")} |`, `|${head.map(() => "---").join("|")}|`, ...d.rows.slice(0, max).map((r) => `| ${r.map(cell).join(" | ")} |`)];
    if (d.total) lines.push(`| ${d.total.map(cell).join(" | ")} |`);
    return `Table ${a.table_id} "${d.table.name}": ${d.rows.length}${d.truncated ? "+" : ""} rows (${d.ms} ms)${d.rows.length > max ? `, first ${max} shown` : ""}.\n${lines.join("\n")}\nQuery: ${d.query}`;
  },
});

export const importFile = tool({
  name: "import_file",
  description: "Import an Excel / CSV file attached in the chat (its file id) as a raw source of the analysis: a SQL table raw_<source id> with typed columns, all its rows. Then make analysis tables on it (source_id), or SELECT from it.",
  args: z.object({ file_id: z.string(), sheet: z.string().optional().describe("The sheet (default: the first with data)."), analysis_id: z.number().int().optional() }),
  changes: true,
  async run(a, ctx) {
    const id = analysisOf(ctx, a.analysis_id);
    ctx.status("Importing the file…");
    const sourceId = await importSource(id, a.file_id.replace(/^file:/, ""), a.sheet);
    const s = row<{ name: string; raw_table: string; row_count: number; columns: string }>("SELECT name, raw_table, row_count, columns FROM source WHERE id = ?", sourceId)!;
    ctx.effect("analysis", { ids: [id] });
    return `Source ${sourceId} "${s.name}": table ${s.raw_table}, ${s.row_count} rows, columns ${s.columns}.`;
  },
});
