/**
 * The Library as files (a sandbox's documentation/): one folder per semantic model, one markdown per report and per
 * document. The database stays the reference: an item's files are written again when it changed there, removed with it.
 * Only what the sandbox's project may use (its settings › Library).
 */
import { createHash } from "node:crypto";
import { existsSync } from "node:fs";
import { mkdir, readFile, rename, rm, rmdir, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { rows } from "../db";
import { allowedSql, idsOf, withAccess } from "../library/access";
import type { ProjectRow } from "../projects";

export const DOCUMENTATION = "documentation";
/** Changed with the files' format: everything is written again. */
const FORMAT = 1;
type State = { format: number; items: Record<string, { signature: string; files: string[] }> };
type Item = { key: string; signature: string; files: () => Record<string, string> };

const slug = (name: string) => name.normalize("NFD").replace(/\p{M}/gu, "").replace(/[^\p{L}\p{N}]+/gu, "-").replace(/^-+|-+$/g, "").toLowerCase().slice(0, 50) || "item";
const line = (s: string | null | undefined) => (s ?? "").replace(/\s+/g, " ").trim();
const cell = (s: unknown) => line(String(s ?? "")).replace(/\|/g, "\\|");
/** A value of a .csv; one that a spreadsheet would run as a formula is made a text. */
const csv = (v: unknown) => {
  const s = String(v ?? "");
  const t = /^[=+@-]/.test(s) && !/^-?[\d.,]+$/.test(s) ? `'${s}` : s;
  return /[",\r\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t;
};
const table = (head: string[], lines: unknown[][]) => (lines.length ? [`| ${head.join(" | ")} |`, `|${head.map(() => "---").join("|")}|`, ...lines.map((l) => `| ${l.map(cell).join(" | ")} |`)].join("\n") : "(none)");
const part = (title: string, body: string | false | undefined | null) => (body ? `## ${title}\n\n${body}\n` : "");
const doc = (...parts: (string | false | null | undefined)[]) => `${parts.filter(Boolean).join("\n").trim()}\n`;
const hash = (v: unknown) => createHash("sha1").update(JSON.stringify(v)).digest("hex");

type Dataset = { id: number; name: string; description: string | null; url: string | null; source: string | null; refreshed_at: string | null };
type Report = Dataset & { dataset_id: number | null; detail: string; updated_at: string };
type Resource = { id: number; name: string; description: string | null; url: string; type: string | null; characters: number | null; error: string | null; last_refresh: string | null; modified_at: string | null };

function modelFiles(d: Dataset, dir: string): Record<string, string> {
  const tables = rows("SELECT * FROM model_table WHERE dataset_id = ? ORDER BY name", d.id);
  const columns = rows("SELECT * FROM model_column WHERE dataset_id = ? ORDER BY table_name, id", d.id);
  const measures = rows("SELECT * FROM measure WHERE dataset_id = ? ORDER BY table_name, folder, name", d.id);
  const relationships = rows("SELECT * FROM relationship WHERE dataset_id = ? ORDER BY from_table, id", d.id);
  const hierarchies = rows("SELECT * FROM hierarchy WHERE dataset_id = ? ORDER BY table_name, id", d.id);
  const reports = rows<{ id: number; name: string }>(`SELECT id, name FROM report WHERE dataset_id = ? AND kind = 'library'${allowedSql("report")} ORDER BY name`, d.id);
  return {
    [`${dir}/model.md`]: doc(
      `# ${line(d.name)}\n\nSemantic model, dataset_id ${d.id}. ${line(d.description)}\n${d.url ? `Link: ${d.url}\n` : ""}Read from Power BI: ${d.refreshed_at ?? "?"}. ${measures.length} measures (measures.md), ${columns.length} columns (columns.csv).${d.source === "info" ? " The formulas of the measures may be missing (no right to read them)." : ""}\n`,
      part("Tables", table(["Table", "Kind", "Rows", "Columns", "Measures", "Description"], tables.map((t) => [`${t.name}${t.hidden ? " (hidden)" : ""}`, t.kind, t.row_count, columns.filter((c) => c.table_id === t.id).length, measures.filter((m) => m.table_id === t.id).length, t.description]))),
      part("Relationships", table(["From", "To", "Cardinality", ""], relationships.map((r) => [`'${r.from_table}'[${r.from_column}]`, `'${r.to_table}'[${r.to_column}]`, r.cardinality, [r.both_directions && "both directions", !r.active && "inactive"].filter(Boolean).join(", ")]))),
      hierarchies.length > 0 && part("Hierarchies", hierarchies.map((h) => `- '${h.table_name}' ${h.name}: ${h.levels}`).join("\n")),
      part("Calculated tables, parameters and calculation groups", tables.filter((t) => t.expression && t.kind).map((t) => `### ${t.name}\n\n\`\`\`dax\n${t.expression.trim()}\n\`\`\``).join("\n\n")),
      reports.length > 0 && part("Reports on this model", reports.map((r) => `- report_id ${r.id}: ${line(r.name)}`).join("\n")),
    ),
    [`${dir}/measures.md`]: doc(
      `# Measures of ${line(d.name)} (dataset_id ${d.id})\n`,
      measures.map((m) => `## [${m.name}]\n\n${[`Table '${m.table_name}'`, m.folder && `folder ${m.folder}`, m.format && `format ${m.format}`, m.hidden && "hidden"].filter(Boolean).join(", ")}.${m.description ? ` ${line(m.description)}` : ""}\n${m.expression ? `\n\`\`\`dax\n${m.expression.trim()}\n\`\`\`\n` : ""}`).join("\n") || "(none)",
    ),
    [`${dir}/columns.csv`]: `${[["table", "column", "type", "description", "hidden", "format", "sort_by", "examples", "expression"], ...columns.map((c) => [c.table_name, c.name, c.data_type, c.description, c.hidden, c.format, c.sort_by, c.sample_values, c.expression])].map((l) => l.map(csv).join(",")).join("\r\n")}\r\n`,
  };
}

function reportFile(r: Report, path: string): Record<string, string> {
  const pages = rows("SELECT * FROM page WHERE report_id = ? ORDER BY position, id", r.id);
  const visuals = rows("SELECT * FROM visual WHERE report_id = ? ORDER BY y, x", r.id);
  const fields = new Map<number, Record<string, any>[]>();
  for (const f of rows("SELECT * FROM visual_field WHERE report_id = ? ORDER BY position", r.id)) fields.set(f.visual_id, [...(fields.get(f.visual_id) ?? []), f]);
  const filters = rows("SELECT * FROM filter WHERE report_id = ? ORDER BY id", r.id);
  const measures = rows("SELECT * FROM report_measure WHERE report_id = ? ORDER BY name", r.id);
  const filterText = (list: Record<string, any>[]) => list.map((f) => `${f.field} ${f.operator}${f.values && f.values !== "[]" ? ` ${line(typeof f.values === "string" ? f.values : JSON.stringify(f.values)).slice(0, 300)}` : ""}`).join("; ");
  const of = (page: number | null) => filters.filter((f) => !f.visual_id && (f.page_id ?? null) === page);
  return {
    [path]: doc(
      `# ${line(r.name)}\n\nPower BI report, report_id ${r.id}${r.dataset_id ? `, on dataset_id ${r.dataset_id}` : ""}. ${line(r.description)}\n${r.url ? `Link: ${r.url}\n` : ""}Read from Power BI: ${r.refreshed_at ?? "?"}${r.detail === "embed" ? " (from its embed: no formats, bookmarks or report measures)" : ""}. Seen with \`get_report_screenshot --report_id ${r.id} --page "<page>"\`.\n`,
      of(null).length > 0 && `Filters of the report: ${filterText(of(null))}\n`,
      ...pages.map((p) =>
        part(`${line(p.display_name)} (page ${p.name}${p.hidden ? ", hidden" : ""}${p.page_type ? `, ${p.page_type}` : ""})`, [
          of(p.id).length > 0 && `Filters of the page: ${filterText(of(p.id))}\n`,
          table(["Visual", "Type", "Title or text", "Fields", "Filters"], visuals.filter((v) => v.page_id === p.id && (fields.has(v.id) || v.title || v.text)).map((v) => [v.name, v.type, v.title ?? line(v.text).slice(0, 200), (fields.get(v.id) ?? []).map((f) => `${f.role}: ${f.field}${f.display_name ? ` "${f.display_name}"` : ""}`).join("; "), filterText(filters.filter((f) => f.visual_id === v.id))])),
        ].filter(Boolean).join("\n")),
      ),
      measures.length > 0 && part("Measures of the report", measures.map((m) => `### [${m.name}]\n\n\`\`\`dax\n${m.expression.trim()}\n\`\`\``).join("\n\n")),
    ),
  };
}

const resourceFile = (r: Resource, path: string): Record<string, string> => {
  const markdown = rows<{ markdown: string | null }>("SELECT markdown FROM resource WHERE id = ?", r.id)[0]?.markdown;
  return { [path]: doc(`<!-- ${line(r.name).replace(/-->/g, "")} | document ${r.id} | ${r.url} | read ${r.last_refresh ?? "?"} -->`, r.description && `> ${line(r.description)}\n`, r.error && `> Could not be read: ${line(r.error)}\n`, markdown) };
};

const put = async (abs: string, text: string) => {
  await mkdir(dirname(abs), { recursive: true });
  // Whole or not at all: an agent may be reading it.
  const temp = `${abs}.${process.pid}.tmp`;
  await writeFile(temp, text);
  await rename(temp, abs).catch(async () => (await writeFile(abs, text), await rm(temp, { force: true })));
};

const running = new Map<string, Promise<number>>();
/** Brings documentation/ up to date; the number of items written or removed. One at a time by folder. */
export function syncDocumentation(project: ProjectRow, force = false): Promise<number> {
  const now = running.get(project.path);
  if (now && !force) return now;
  const run = (now ?? Promise.resolve(0)).catch(() => 0).then(() => withAccess(project, () => sync(project, force)));
  running.set(project.path, run);
  const end = () => running.get(project.path) === run && running.delete(project.path);
  run.then(end, end);
  return run;
}

async function sync(project: ProjectRow, force: boolean): Promise<number> {
  const root = join(project.path, DOCUMENTATION);
  const stateFile = join(root, ".state.json");
  let state: State = { format: FORMAT, items: {} };
  try {
    state = JSON.parse(await readFile(stateFile, "utf8")) as State;
  } catch {
    // None yet.
  }
  const all = force || state.format !== FORMAT;
  const mine = (kind: "dataset" | "report" | "resource", what: string) => rows<any>(`SELECT ${what} FROM ${kind} WHERE (public = 1 OR owner_id = ?)${kind === "report" ? " AND kind = 'library'" : ""}${allowedSql(kind)} ORDER BY name, id`, project.owner_id);
  const datasets = mine("dataset", "id, name, description, url, source, refreshed_at") as Dataset[];
  const reports = mine("report", "id, name, description, url, detail, dataset_id, refreshed_at, updated_at") as Report[];
  const resources = mine("resource", "id, name, description, url, type, characters, error, last_refresh, modified_at") as Resource[];
  const at = (kind: string, x: { id: number; name: string }) => `${kind}/${slug(x.name)}-${x.id}`;
  const star = (kind: "report" | "dataset" | "resource", id: number) => (idsOf(project.favorites, kind).includes(id) ? "★" : "");
  const items: Item[] = [
    ...datasets.map((d) => ({ key: `dataset:${d.id}`, signature: hash([d, reports.filter((r) => r.dataset_id === d.id).map((r) => [r.id, r.name])]), files: () => modelFiles(d, at("models", d)) })),
    ...reports.map((r) => ({ key: `report:${r.id}`, signature: hash(r), files: () => reportFile(r, `${at("reports", r)}.md`) })),
    ...resources.map((r) => ({ key: `resource:${r.id}`, signature: hash(r), files: () => resourceFile(r, `${at("documents", r)}.md`) })),
    {
      key: "index", signature: hash([datasets, reports, resources, project.favorites, project.instructions]),
      files: () => ({
        "INDEX.md": doc(
          "# The Library\n\nWritten by the app, up to date with it; never edit these files. ★: chosen by the user for this work, use them first.\n",
          project.instructions?.trim() && part("The user's instructions for this project", project.instructions.trim()),
          part("Semantic models", table(["", "dataset_id", "Name", "Description", "Files"], datasets.map((d) => [star("dataset", d.id), d.id, d.name, d.description, `${at("models", d)}/`]))),
          part("Reports", table(["", "report_id", "Name", "dataset_id", "Description", "File"], reports.map((r) => [star("report", r.id), r.id, r.name, r.dataset_id, r.description, `${at("reports", r)}.md`]))),
          part("Documents", table(["", "id", "Name", "Description", "Characters", "File"], resources.map((r) => [star("resource", r.id), r.id, r.name, r.description, r.characters, `${at("documents", r)}.md`]))),
        ),
      }),
    },
  ];
  const next: State = { format: FORMAT, items: {} };
  let changed = 0;
  for (const i of items) {
    const known = state.items[i.key];
    if (!all && known?.signature === i.signature && known.files.every((f) => existsSync(join(root, f)))) {
      next.items[i.key] = known;
      continue;
    }
    const files = i.files();
    for (const [path, text] of Object.entries(files)) await put(join(root, path), text);
    next.items[i.key] = { signature: i.signature, files: Object.keys(files) };
    changed++;
  }
  // The files of an item removed or renamed (only those written here).
  const kept = new Set(Object.values(next.items).flatMap((i) => i.files));
  for (const f of new Set(Object.values(state.items).flatMap((i) => i.files))) {
    if (kept.has(f) || !/^(models|reports|documents)\/[^/]+(\/[^/]+)?$/.test(f) || f.includes("..")) continue;
    const abs = join(root, f);
    await rm(abs, { force: true });
    if (f.startsWith("models/")) await rmdir(dirname(abs)).catch(() => undefined);
    changed++;
  }
  if (changed || state.format !== FORMAT) await put(stateFile, JSON.stringify(next));
  return changed;
}
