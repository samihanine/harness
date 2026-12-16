/**
 * Semantic models in the library: added by link, read with the best source the user's rights allow (TMDL, else DAX
 * INFO views: server/pbi/model.ts) and written as rows (tables, columns with value samples, measures, relationships,
 * hierarchies). "Refresh" reads the model again. The rows are the model for every tool (field checks, DAX help).
 */
import { parseLink } from "@shared/links";
import type { Ref } from "@shared/types";
import { readModel, type ModelInfo } from "../pbi/model";
import { resolveDataset } from "../pbi/resolve";
import { currentUserId, row, rows, run, sqlite } from "../db";

export type DatasetRow = { id: number; name: string; description: string | null; url: string | null; pbi_id: string; workspace_id: string | null; app_id: string | null; source: string | null; warnings: string | null; owner_id: number | null; public: number; refreshed_at: string | null };

export const datasetRef = (d: Pick<DatasetRow, "pbi_id" | "workspace_id">): Ref => ({ id: d.pbi_id, groupId: d.workspace_id ?? undefined });

/** The library model of a Power BI id the user can see. */
export const datasetByPbi = (pbiId: string) => row<DatasetRow>("SELECT * FROM dataset WHERE pbi_id = ? AND (public = 1 OR owner_id = ?) ORDER BY id LIMIT 1", pbiId, currentUserId());
export const datasetRow = (id: number) => row<DatasetRow>("SELECT * FROM dataset WHERE id = ?", id);

/** Adds a model by its link (or Power BI id): returns its row id (the existing one when already there). */
export async function addDataset(link: string, o: { description?: string; public?: boolean; ref?: Ref } = {}): Promise<number> {
  const l = o.ref ? undefined : parseLink(link);
  const ref: Ref = o.ref ?? { id: l?.dataset ?? l?.bare ?? "", groupId: l?.groupId, appId: l?.appId };
  if (!/^[0-9a-f-]{36}$/i.test(ref.id)) throw new Error("Not a semantic model link: open the model in Power BI and copy its address.");
  const known = datasetByPbi(ref.id);
  if (known) return known.id;
  const meta = await resolveDataset(ref);
  const info = await readModel({ id: meta.id, groupId: meta.groupId });
  const id = sqlite
    .query<{ id: number }, any[]>("INSERT INTO dataset (name, description, url, pbi_id, workspace_id, app_id, owner_id, public) VALUES (?, ?, ?, ?, ?, ?, ?, ?) RETURNING id")
    .get(meta.name, o.description ?? null, link || null, meta.id, meta.groupId ?? null, ref.appId ?? null, currentUserId(), o.public === false ? 0 : 1)!.id;
  writeModel(id, info);
  return id;
}

/** Reads a model again (its rows replaced; its name and description kept). */
export async function refreshDataset(id: number) {
  const d = datasetRow(id);
  if (!d) throw new Error(`No semantic model ${id}`);
  const info = await readModel(datasetRef(d));
  writeModel(id, info);
}

/** The model's rows from what was read. */
export function writeModel(id: number, info: ModelInfo) {
  sqlite.transaction(() => {
    for (const t of ["hierarchy", "relationship", "measure", "model_column", "model_table"]) run(`DELETE FROM ${t} WHERE dataset_id = ?`, id);
    const table = sqlite.query<{ id: number }, any[]>("INSERT INTO model_table (dataset_id, name, description, hidden, kind, row_count, expression) VALUES (?, ?, ?, ?, ?, ?, ?) RETURNING id");
    const column = sqlite.query("INSERT INTO model_column (dataset_id, table_id, table_name, name, data_type, description, hidden, format, expression, category, sort_by, sample_values) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)");
    const measure = sqlite.query("INSERT INTO measure (dataset_id, table_id, table_name, name, expression, format, description, folder, hidden, total) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)");
    const hierarchy = sqlite.query("INSERT INTO hierarchy (dataset_id, table_id, table_name, name, levels) VALUES (?, ?, ?, ?, ?)");
    for (const t of info.tables) {
      const tid = table.get(id, t.name, t.description ?? null, t.hidden ? 1 : 0, t.kind ?? null, t.rows ?? null, t.extra ?? null)!.id;
      for (const c of t.columns) column.run(id, tid, t.name, c.name, c.type ?? null, c.description ?? null, c.hidden ? 1 : 0, c.format ?? null, c.expression ?? null, c.category ?? null, c.sortBy ?? null, c.values ?? null);
      for (const m of t.measures) measure.run(id, tid, t.name, m.name, m.expression ?? null, m.format ?? null, m.description ?? null, m.folder ?? null, m.hidden ? 1 : 0, m.total ?? null);
      for (const h of t.hierarchies) {
        const m = h.match(/^(.*?) \((.*)\)$/);
        hierarchy.run(id, tid, t.name, m ? m[1] : h, m ? m[2].split(" › ").join(", ") : null);
      }
    }
    const rel = sqlite.query("INSERT INTO relationship (dataset_id, from_table, from_column, to_table, to_column, cardinality, both_directions, active) VALUES (?, ?, ?, ?, ?, ?, ?, ?)");
    const split = (ref: string) => ref.match(/^'?(.*?)'?\[(.*)\]$/) ?? [ref, ref, ""];
    for (const r of info.relationships) {
      const [, ft, fc] = split(r.from);
      const [, tt, tc] = split(r.to);
      rel.run(id, ft, fc, tt, tc, r.cardinality, r.both ? 1 : 0, r.active ? 1 : 0);
    }
    run("UPDATE dataset SET source = ?, warnings = ?, refreshed_at = CURRENT_TIMESTAMP WHERE id = ?", info.source, info.warnings.join("\n") || null, id);
  })();
}

/** A model as the engines take it (field checks, DAX help), from its rows. */
export function modelOfRows(id: number): ModelInfo | undefined {
  const d = datasetRow(id);
  if (!d) return undefined;
  const tables = rows<{ id: number; name: string; description: string | null; hidden: number; kind: string | null; row_count: number | null; expression: string | null }>("SELECT * FROM model_table WHERE dataset_id = ? ORDER BY id", id);
  const columns = rows<Record<string, any>>("SELECT * FROM model_column WHERE dataset_id = ? ORDER BY id", id);
  const measures = rows<Record<string, any>>("SELECT * FROM measure WHERE dataset_id = ? ORDER BY id", id);
  const hierarchies = rows<Record<string, any>>("SELECT * FROM hierarchy WHERE dataset_id = ? ORDER BY id", id);
  const rels = rows<Record<string, any>>("SELECT * FROM relationship WHERE dataset_id = ?", id);
  const opt = <T>(v: T | null) => v ?? undefined;
  return {
    source: (d.source as ModelInfo["source"]) ?? "info",
    readAt: d.refreshed_at ?? "",
    roles: [],
    warnings: d.warnings ? d.warnings.split("\n") : [],
    relationships: rels.map((r) => ({ from: `'${r.from_table}'[${r.from_column}]`, to: `'${r.to_table}'[${r.to_column}]`, cardinality: r.cardinality ?? "", both: !!r.both_directions, active: !!r.active })),
    tables: tables.map((t) => ({
      name: t.name,
      description: opt(t.description),
      hidden: !!t.hidden,
      kind: opt(t.kind) as ModelInfo["tables"][number]["kind"],
      rows: opt(t.row_count),
      extra: opt(t.expression),
      columns: columns.filter((c) => c.table_id === t.id).map((c) => ({ name: c.name, type: opt(c.data_type), description: opt(c.description), hidden: !!c.hidden, format: opt(c.format), expression: opt(c.expression), category: opt(c.category), sortBy: opt(c.sort_by), values: opt(c.sample_values) })),
      measures: measures.filter((m) => m.table_id === t.id).map((m) => ({ name: m.name, expression: opt(m.expression), format: opt(m.format), description: opt(m.description), folder: opt(m.folder), hidden: !!m.hidden, total: opt(m.total) })),
      hierarchies: hierarchies.filter((h) => h.table_id === t.id).map((h) => `${h.name} (${(h.levels ?? "").split(", ").join(" › ")})`),
    })),
  };
}
