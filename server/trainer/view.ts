/**
 * The Trainer's view changed in SQL (report_state, report_state_filter), applied on the user's screen through the
 * browser actions (src/tools/browser/report-actions.ts), then read back into the rows (what the report really shows:
 * a refused slicer selection lands as a page filter). Slicer values are checked against the model; a hierarchy slicer
 * takes a tree — paths, or a date range turned into its years, months and days read from the model.
 */
import type { Ref } from "@shared/types";
import { checkValues, dax } from "../pbi/dax";
import type { ModelInfo } from "../pbi/model";
import { onChange, type Change, type HookContext } from "../db/sql";
import { row, run, sqlite } from "../db";
import { datasetRef, datasetRow } from "../library/datasets";
import { reportModel } from "../elements/report";

type Target = { table: string; column?: string; measure?: string; hierarchy?: string; hierarchyLevel?: string };
type Node = { value: unknown; operator: "Selected" | "Inherited"; children?: Node[] };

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

/** The tree of a hierarchy slicer: each path's last level Selected, its parents Inherited. */
export function tree(paths: unknown[][]): Node[] {
  const root: Node[] = [];
  for (const path of paths) {
    let level = root;
    path.forEach((value, i) => {
      const last = i === path.length - 1;
      let node = level.find((n) => n.value === value);
      if (!node) level.push((node = { value, operator: last ? "Selected" : "Inherited", ...(last ? {} : { children: [] }) }));
      if (!last) level = (node.children ??= []);
    });
  }
  return root;
}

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

type Browser = NonNullable<HookContext["browser"]>;
type ViewRows = { page_name: string; slicers: { visual_name: string; title?: string; table: string; column: string; operator: string; values: unknown[] }[]; page: { table: string; column: string; operator: string; values: unknown[] }[]; report: { table: string; column: string; operator: string; values: unknown[] }[] };

/** Reads the view on screen into the conversation's rows (no change noted: it is what the user did). */
export async function syncView(conversationId: string, reportId: number, browser: Browser) {
  const v = (await browser("report.view")) as ViewRows;
  sqlite.transaction(() => {
    run("INSERT INTO report_state (conversation_id, report_id, page_name, updated_at) VALUES (?, ?, ?, CURRENT_TIMESTAMP) ON CONFLICT(conversation_id) DO UPDATE SET report_id = excluded.report_id, page_name = excluded.page_name, updated_at = CURRENT_TIMESTAMP", conversationId, reportId, v.page_name);
    run("DELETE FROM report_state_filter WHERE conversation_id = ?", conversationId);
    const insert = sqlite.query("INSERT INTO report_state_filter (conversation_id, scope, visual_name, field, operator, \"values\") VALUES (?, ?, ?, ?, ?, ?)");
    const field = (f: { table: string; column: string }) => `'${f.table.replace(/'/g, "''")}'[${f.column}]`;
    for (const s of v.slicers) insert.run(conversationId, "slicer", s.visual_name, field(s), s.operator, JSON.stringify(s.values));
    for (const f of v.page) insert.run(conversationId, "page", null, field(f), f.operator, JSON.stringify(f.values));
    for (const f of v.report) insert.run(conversationId, "report", null, field(f), f.operator, JSON.stringify(f.values));
  })();
  return v;
}

const split = (field: string) => {
  const m = field.trim().replace(/^(\w+)\[/, "'$1'[").match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
  if (!m) throw new Error(`"${field}" is not a column ('Table'[Column])`);
  return { table: m[1].replace(/''/g, "'"), column: m[2] };
};
const parseValues = (v: unknown) => {
  if (v === null || v === undefined || v === "") return [];
  try {
    const x = JSON.parse(String(v));
    return Array.isArray(x) ? x : [x];
  } catch {
    throw new Error(`values must be a JSON list, e.g. ["2025"]: got ${v}`);
  }
};

/** A slicer's new selection on screen: values (checked), paths or a date range for a hierarchy, or everything. */
async function applySlicer(browser: Browser, model: Ref | undefined, info: ModelInfo | undefined, name: string, operator: string, values: unknown[]) {
  const state = (await browser("report.state")) as { slicers: { name: string; title?: string; fields: { table: string; column: string }[]; targets?: Target[] }[] };
  const s = state.slicers.find((x) => x.name === name);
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
    args = { ...args, hierarchy: tree(paths), fallback };
  } else if (!clear) {
    const f = s.fields[0];
    const checked = !range && f && model && operator === "in" ? await checkValues(model, f.table, f.column, values) : values;
    args = { ...args, values: range ? undefined : checked, range };
  }
  return (await browser("report.setSlicer", args)) as { note?: string };
}

onChange("conversation", {
  apply: async (changes, ctx) => {
    const view = changes.filter((c) => c.table === "report_state" || c.table === "report_state_filter");
    if (!view.length) return;
    if (!ctx.browser || !ctx.conversationId) throw new Error("The report's view is changed on the Trainer's screen only.");
    const state = row<{ report_id: number; page_name: string | null }>("SELECT report_id, page_name FROM report_state WHERE conversation_id = ?", ctx.conversationId);
    if (!state) throw new Error("No report on screen.");
    const report = row<{ dataset_id: number | null }>("SELECT dataset_id FROM report WHERE id = ?", state.report_id);
    const d = report?.dataset_id ? datasetRow(report.dataset_id) : undefined;
    const model = d ? datasetRef(d) : undefined;
    const info = reportModel(report?.dataset_id ?? null);
    const notes: string[] = [];
    const pageChange = view.find((c) => c.table === "report_state" && c.before?.page_name !== c.after?.page_name && c.after?.page_name);
    if (pageChange) {
      ctx.status?.("Changing the page on screen…");
      await ctx.browser("report.setPage", { page: pageChange.after!.page_name });
    }
    for (const c of view.filter((x) => x.table === "report_state_filter")) {
      const r = c.after ?? c.before!;
      if (r.conversation_id !== ctx.conversationId) throw new Error("Only this conversation's view can be changed.");
      const values = c.op === "delete" ? [] : parseValues(r.values);
      if (r.scope === "slicer") {
        if (pageChange) throw new Error("Change the page first, then (next call) its slicers: the rows of the new page's slicers are read when it shows.");
        ctx.status?.("Selecting in the slicer…");
        const done = await applySlicer(ctx.browser, model, info, r.visual_name, r.operator, values);
        if (done?.note) notes.push(done.note);
      } else {
        const f = split(r.field);
        const checked = values.length && model && r.operator === "in" && !Array.isArray(values[0]) ? await checkValues(model, f.table, f.column, values) : values;
        await ctx.browser("report.setFilter", { ...f, operator: r.operator, values: checked, clear: c.op === "delete" || !values.length, level: r.scope === "report" ? "report" : "page" });
      }
    }
    // What the screen shows now, back in the rows.
    const v = await syncView(ctx.conversationId, state.report_id, ctx.browser);
    ctx.effect?.("view");
    return `${notes.join(" ")} The screen shows page ${v.page_name}; its slicers and filters are in report_state_filter.`.trim();
  },
});

export type { Change };
