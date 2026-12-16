/**
 * Analyses changed in SQL. Checks: tables' sources belong to the analysis, columns and filters name what the source
 * has (model columns and measures, raw columns); effects: the changed tables are computed (a query Power BI or SQLite
 * refuses undoes the batch, with the reason) and their first rows given back, the screen shown again.
 */
import { onChange } from "../db/sql";
import { tableData, tableRows, checkTable, modelOf } from "../analysis/compute";
import { dropOrphanRawTables } from "../analysis/sources";

const preview = (d: Awaited<ReturnType<typeof tableData>>, n = 8) => {
  const head = `| ${d.columns.map((c) => c.name).join(" | ")} |`;
  const lines = d.rows.slice(0, n).map((r) => `| ${r.map((v) => (v === null || v === undefined ? "" : String(v))).join(" | ")} |`);
  return [head, ...lines, d.rows.length > n ? `… ${d.rows.length - n} more rows` : "", d.total ? `Total: ${d.total.filter((v) => v !== null).join(" | ")}` : ""].filter(Boolean).join("\n");
};

onChange("analysis", {
  check: (conn, changes) => {
    for (const c of changes.filter((x) => x.after)) {
      const a = c.after!;
      if (c.table === "analysis_table" && a.source_id) {
        const s = conn.query<{ analysis_id: number }, [number]>("SELECT analysis_id FROM main.source WHERE id = ?").get(a.source_id);
        if (!s || s.analysis_id !== a.analysis_id) throw new Error(`analysis_table ${a.id}: source ${a.source_id} is not a source of analysis ${a.analysis_id}.`);
      }
      if (["analysis_column", "analysis_filter", "analysis_format"].includes(c.table)) {
        const t = conn.query<{ analysis_id: number }, [number]>("SELECT analysis_id FROM main.analysis_table WHERE id = ?").get(a.table_id);
        if (!t || t.analysis_id !== a.analysis_id) throw new Error(`${c.table} ${a.id}: table ${a.table_id} is not in analysis ${a.analysis_id}.`);
      }
      if (c.table === "source" && a.type === "semantic_model" && !conn.query("SELECT 1 FROM dataset WHERE id = ?").get(a.dataset_id)) throw new Error(`source ${a.id}: no semantic model ${a.dataset_id} (SELECT id, name FROM dataset).`);
      if (c.table === "source" && a.type === "raw_data" && c.op === "insert") throw new Error("A raw data source is added with import_file (the uploaded file becomes its table).");
    }
  },
  apply: async (changes, ctx) => {
    if (changes.some((c) => c.table === "source" && c.op === "delete")) dropOrphanRawTables();
    const tables = new Set<number>();
    for (const c of changes) {
      const r = c.after ?? c.before!;
      if (c.table === "analysis_table" && c.after) tables.add(r.id);
      if (["analysis_column", "analysis_filter", "analysis_format"].includes(c.table)) tables.add(r.table_id);
    }
    const out: string[] = [];
    for (const id of [...tables].slice(0, 4)) {
      let t;
      try {
        t = tableRows(id);
      } catch {
        continue; // removed
      }
      const errors = checkTable(t, modelOf);
      if (errors.length) throw new Error(`Table "${t.table.name}": ${errors.join("; ")}`);
      if (!t.columns.length && !t.table.query) continue;
      ctx.status?.(`Computing "${t.table.name}"…`);
      try {
        const d = await tableData(id, true);
        out.push(`Table ${id} "${t.table.name}" (${d.rows.length} rows, ${d.ms} ms):\n${preview(d)}`);
      } catch (e) {
        throw new Error(`Table "${t.table.name}" cannot be computed: ${e instanceof Error ? e.message : String(e)}`);
      }
    }
    ctx.effect?.("analysis", { ids: [...new Set(changes.map((c) => c.element!.id))] });
    return out.join("\n\n");
  },
});
