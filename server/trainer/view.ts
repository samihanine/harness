/**
 * A `-trainer.json` file: a library report with the page, slicers and filters shown. The user's changes on screen are
 * saved in it by the app; the assistant changes the view through the browser actions (src/tools/browser/report-actions.ts),
 * then what the report really shows is written back (a refused slicer selection lands as a page filter). Values are
 * checked against the model; a hierarchy slicer takes a tree — paths, or a date range turned into its years, months
 * and days read from the model.
 */
import type { Ref } from "@shared/types";
import { checkValues, dax } from "../pbi/dax";
import type { ModelInfo } from "../pbi/model";
import { readFile, writeFile } from "node:fs/promises";
import { hierarchyTree, viewToFile, type ReportView, type TrainerFile } from "@shared/trainer";
import { parseLink, reportUrl, type ViewFilter } from "@shared/links";
import { baseName } from "@shared/files";
import { datasetRef, datasetRow } from "../library/datasets";
import { isAllowed } from "../library/access";
import { addReport, reportRef, type ReportRow } from "../library/reports";
import { currentUserId, row } from "../db";
import { reportModel } from "../elements/report";
import { resolvePath, type ProjectRow } from "../projects";

type Target = { table: string; column?: string; measure?: string; hierarchy?: string; hierarchyLevel?: string };

const col = (t: string, c: string) => `'${t.replace(/'/g, "''")}'[${c.replace(/]/g, "]]")}]`;
const DATE_PARTS: Record<string, (d: string) => string> = {
  year: (d) => `YEAR(${d})`,
  quarter: (d) => `"Qtr " & QUARTER(${d})`,
  // The automatic date hierarchy names months in English, whatever the model's language.
  month: (d) => `SWITCH(MONTH(${d}), ${["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"].map((m, i) => `${i + 1}, "${m}"`).join(", ")})`,
  day: (d) => `DAY(${d})`,
};

/** The column of each level of a hierarchy slicer (or how to compute it from a date, for automatic date hierarchies). */
function levelsOf(targets: Target[], info: ModelInfo | undefined) {
  const table = info?.tables.find((t) => t.name === targets[0]?.table);
  const hierarchy = targets[0]?.hierarchy && table?.hierarchies.map((h) => h.match(/^(.+) \((.+)\)$/)).find((m) => m?.[1] === targets[0].hierarchy);
  const columns = hierarchy ? hierarchy[2].split(" › ") : [];
  return targets.map((t, i) => {
    const name = t.column ?? t.hierarchyLevel ?? "";
    const real = table?.columns.find((c) => c.name === name)?.name ?? (columns.length === targets.length ? columns[i] : undefined);
    return { table: t.table, column: real, part: real ? undefined : DATE_PARTS[name.toLowerCase()], name };
  });
}

/** The date column a range applies to: the one given, the lowest date level, else the table's date column. */
function dateColumn(targets: Target[], info: ModelInfo | undefined, given?: string) {
  const table = info?.tables.find((t) => t.name === targets[0]?.table);
  if (!table) return given;
  if (given) return table.columns.find((c) => c.name.toLowerCase() === given.toLowerCase())?.name ?? given;
  const dates = table.columns.filter((c) => /date/i.test(c.type ?? ""));
  const level = [...targets].reverse().find((t) => dates.some((c) => c.name === (t.column ?? t.hierarchyLevel)));
  return level?.column ?? level?.hierarchyLevel ?? (dates.find((c) => /^date$/i.test(c.name)) ?? dates[0])?.name ?? targets[0]?.hierarchy?.replace(/ ?Hierarchy$/i, "");
}

const isoDate = (v: string | number) => {
  const d = new Date(String(v));
  if (Number.isNaN(d.getTime())) throw new Error(`"${v}" is not a date (give it as YYYY-MM-DD).`);
  return `DATE(${d.getUTCFullYear()}, ${d.getUTCMonth() + 1}, ${d.getUTCDate()})`;
};

/** The paths of the dates between from and to, one per date, as the slicer's levels show them. */
export async function datePaths(model: Ref, targets: Target[], info: ModelInfo | undefined, range: { from?: string | number; to?: string | number; column?: string }) {
  const table = targets[0].table;
  const date = dateColumn(targets, info, range.column);
  if (!date) throw new Error(`No date column found in '${table}' for this range: give range.column.`);
  const d = col(table, date);
  const cond = [range.from !== undefined && `${d} >= ${isoDate(range.from)}`, range.to !== undefined && `${d} < ${isoDate(range.to)} + 1`].filter(Boolean).join(" && ") || "TRUE()";
  const levels = levelsOf(targets, info);
  const columns = levels.map((l, i) => `"L${i}", ${l.column ? `CALCULATE(MAX(${col(l.table, l.column)}))` : l.part ? l.part(d) : `BLANK()`}`);
  const rows = await dax(model, `EVALUATE DISTINCT(SELECTCOLUMNS(FILTER(ALL(${d}), ${cond}), ${columns.join(", ")}))`);
  if (!rows.length) throw new Error(`No date of '${table}'[${date}] between ${range.from ?? "…"} and ${range.to ?? "…"}: the model has no data there.`);
  return { paths: rows.map((r) => levels.map((_, i) => r[`L${i}`])), date };
}

type Browser = (action: string, args?: Record<string, unknown>) => Promise<unknown>;

export const splitField = (field: string) => {
  const m = field.trim().replace(/^(\w+)\[/, "'$1'[").match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
  if (!m) throw new Error(`"${field}" is not a column ('Table'[Column])`);
  return { table: m[1].replace(/''/g, "'"), column: m[2] };
};

/* ------------------------------------------ The file ------------------------------------------ */

const bad = (m: string) => Object.assign(new Error(m), { status: 400 });

export async function readTrainer(project: Pick<ProjectRow, "path">, path: string): Promise<TrainerFile> {
  const text = await readFile(resolvePath(project, path), "utf8").catch(() => { throw Object.assign(new Error(`No file ${path}.`), { status: 404 }); });
  let f: TrainerFile;
  try {
    f = JSON.parse(text.replace(/^\uFEFF/, ""));
  } catch (e) {
    throw bad(`${path} is not valid JSON: ${e instanceof Error ? e.message : e}`);
  }
  if (!f || typeof f.url !== "string" || !parseLink(f.url)?.report) throw bad(`${path}: "url" must be the Power BI link of a report.`);
  return f;
}

export const writeTrainer = (project: Pick<ProjectRow, "path">, path: string, f: TrainerFile) => writeFile(resolvePath(project, path), `${JSON.stringify(f, null, 2)}\n`);

/** The library's row of the file's report (added to the library, for its user only, at the first use). */
export async function trainerReport(f: TrainerFile): Promise<ReportRow> {
  const id = parseLink(f.url)?.report;
  if (!id) throw bad("The trainer file's url is not a report's link.");
  const find = () => row<ReportRow>("SELECT * FROM report WHERE pbi_id = ? AND kind = 'library' AND (public = 1 OR owner_id = ?) ORDER BY id LIMIT 1", id, currentUserId());
  const known = find();
  if (known && !isAllowed("report", known.id)) throw bad(`The report "${known.name}" is not available in this project (Project settings › Library).`);
  if (known) return known;
  await addReport(f.url, { public: false });
  const r = find();
  if (!r) throw new Error("This report could not be added to the library.");
  return r;
}

/** A new file for a report of the library. */
export const trainerOf = (r: ReportRow, page?: string): TrainerFile => ({ url: reportUrl({ id: r.pbi_id!, groupId: r.workspace_id ?? undefined, appId: r.app_id ?? undefined }), name: r.name, ...(page ? { page } : {}) });

/** The slicers and filters of a file as filters of the report (a picture, a DAX query). Paths of a hierarchy are left out. */
export const trainerFilters = (f: TrainerFile): ViewFilter[] =>
  [...(f.slicers ?? []), ...(f.filters ?? [])].filter((x) => x.values.length && !Array.isArray(x.values[0])).map((x) => ({ ...splitField(x.field), operator: x.operator, values: x.values }));

/* ------------------------------------------ The screen ------------------------------------------ */

/** A slicer's new selection on screen: values (checked), paths or a date range for a hierarchy, or everything. */
async function applySlicer(browser: Browser, model: Ref | undefined, info: ModelInfo | undefined, name: string, operator: string, values: unknown[]) {
  const state = (await browser("report.state")) as { slicers: { name: string; title?: string; fields: { table: string; column: string }[]; targets?: Target[] }[] };
  const wanted = name.toLowerCase();
  const s = state.slicers.find((x) => x.name === name) ?? state.slicers.find((x) => (x.title ?? "").toLowerCase() === wanted) ?? state.slicers.find((x) => x.fields.some((f) => `'${f.table}'[${f.column}]`.toLowerCase() === wanted || f.column.toLowerCase() === wanted));
  if (!s) throw new Error(`No slicer ${name} on the current page (slicers: ${state.slicers.map((x) => `${x.name} "${x.title ?? ""}"`).join(", ") || "none"}).`);
  const targets = (s.targets ?? s.fields.map((f) => ({ table: f.table, column: f.column }))) as Target[];
  const hierarchical = targets.length > 1 || !!targets[0]?.hierarchyLevel;
  const clear = !values.length;
  const range = operator === "between" ? { from: values[0] as string, to: values[1] as string } : operator === ">=" ? { from: values[0] as string } : operator === "<=" ? { to: values[0] as string } : undefined;
  let args: Record<string, unknown> = { name: s.name, clear };
  if (!clear && hierarchical) {
    let paths: unknown[][] = values.map((v) => (Array.isArray(v) ? v : [v]));
    let fallback: unknown;
    if (range) {
      if (!model) throw new Error("A range on a hierarchy slicer needs the report's model.");
      const r = await datePaths(model, targets, info, range);
      paths = r.paths;
      fallback = { table: targets[0].table, column: r.date, range };
    }
    args = { ...args, hierarchy: hierarchyTree(paths), fallback };
  } else if (!clear) {
    const f = s.fields[0];
    const checked = !range && f && model && operator === "in" ? await checkValues(model, f.table, f.column, values) : values;
    args = { ...args, values: range ? undefined : checked, range };
  }
  return (await browser("report.setSlicer", args)) as { note?: string };
}

export type ViewChange = {
  page?: string;
  slicers?: { slicer: string; operator?: string; values: unknown[] }[];
  filters?: { field: string; operator?: string; values: unknown[]; scope?: "page" | "report" }[];
  /** Everything cleared first (the report as published). */
  reset?: boolean;
};

/** Changes the view on screen, then writes what the report shows in the file. */
export async function changeView(project: ProjectRow, path: string, change: ViewChange, browser: Browser, status?: (l: string) => void) {
  const file = await readTrainer(project, path);
  const report = await trainerReport(file);
  const d = report.dataset_id ? datasetRow(report.dataset_id) : undefined;
  const model = d ? datasetRef(d) : undefined;
  const info = reportModel(report.dataset_id);
  const notes: string[] = [];
  if (change.reset) await browser("report.reset");
  if (change.page) {
    status?.("Changing the page on screen…");
    await browser("report.setPage", { page: change.page });
  }
  for (const s of change.slicers ?? []) {
    status?.("Selecting in the slicer…");
    const done = await applySlicer(browser, model, info, s.slicer, s.operator ?? "in", s.values);
    if (done?.note) notes.push(done.note);
  }
  for (const f of change.filters ?? []) {
    const c = splitField(f.field);
    const op = f.operator ?? "in";
    const checked = f.values.length && model && op === "in" && !Array.isArray(f.values[0]) ? await checkValues(model, c.table, c.column, f.values) : f.values;
    await browser("report.setFilter", { ...c, operator: op, values: checked, clear: !f.values.length, level: f.scope ?? "page" });
  }
  const view = (await browser("report.view")) as ReportView;
  const next = viewToFile(file, view);
  await writeTrainer(project, path, next);
  return { file: next, view, notes };
}

export const refOfTrainer = async (f: TrainerFile) => reportRef(await trainerReport(f));
export const nameOfTrainer = (f: TrainerFile, path: string) => f.name || baseName(path);
