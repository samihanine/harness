/**
 * A `-trainer.json` file and the report on screen: the file as the view's rows, and the browser actions that put the
 * file's view on a report just loaded (or changed on the disk). Used by the app and the server.
 */
import type { TrainerFile } from "./files";

export type { TrainerFile };
type Row = { table: string; column: string; operator: string; values: unknown[] };
/** What the browser reads on the embedded report (report.view). */
export type ReportView = { page_name: string; slicers: (Row & { visual_name: string; title?: string })[]; page: Row[]; report: Row[] };

type Node = { value: unknown; operator: "Selected" | "Inherited"; children?: Node[] };
/** The tree of a hierarchy slicer: each path's last level Selected, its parents Inherited. */
export function hierarchyTree(paths: unknown[][]): Node[] {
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

const field = (f: { table: string; column: string }) => `'${f.table.replace(/'/g, "''")}'[${f.column}]`;
const split = (f: string) => {
  const m = f.trim().replace(/^(\w+)\[/, "'$1'[").match(/^'((?:[^']|'')+)'\[([^\]]+)\]$/);
  return m ? { table: m[1].replace(/''/g, "'"), column: m[2] } : undefined;
};

/** The file with the view now on screen (slicers with a selection only). */
export function viewToFile(file: TrainerFile, v: ReportView): TrainerFile {
  const slicers = v.slicers.filter((s) => s.values.length).map((s) => ({ visual: s.visual_name, ...(s.title ? { title: s.title } : {}), field: field(s), operator: s.operator, values: s.values }));
  const filters = [...v.page.map((f) => ({ scope: "page" as const, f })), ...v.report.map((f) => ({ scope: "report" as const, f }))].map(({ scope, f }) => ({ scope, field: field(f), operator: f.operator, values: f.values }));
  const { page: _p, slicers: _s, filters: _f, ...rest } = file;
  return { ...rest, page: v.page_name, ...(slicers.length ? { slicers } : {}), ...(filters.length ? { filters } : {}) };
}

/** The view a file describes, as one text (two files showing the same view are equal). */
export const viewKey = (f: TrainerFile) => JSON.stringify([f.page ?? "", (f.slicers ?? []).map((s) => [s.visual, s.operator, s.values]), (f.filters ?? []).map((x) => [x.scope, x.field, x.operator, x.values])]);

type Actions = Record<string, (args: any) => Promise<unknown>>;
/** Puts the file's view on the report; what could not be applied is returned. */
export async function applyView(actions: Actions, file: TrainerFile, before?: ReportView): Promise<string[]> {
  const failed: string[] = [];
  const attempt = async (what: string, f: () => Promise<unknown>) => void (await f().catch((e) => failed.push(`${what}: ${e instanceof Error ? e.message : String(e)}`)));
  if (file.page && file.page !== before?.page_name) await attempt(`page ${file.page}`, () => actions["report.setPage"]({ page: file.page }));
  // What is filtered now and no longer in the file.
  for (const scope of ["page", "report"] as const)
    for (const f of before?.[scope] ?? []) if (!(file.filters ?? []).some((x) => x.scope === scope && x.field === field(f))) await attempt(field(f), () => actions["report.setFilter"]({ table: f.table, column: f.column, clear: true, level: scope }));
  for (const s of before?.slicers ?? []) if (s.values.length && !(file.slicers ?? []).some((x) => x.visual === s.visual_name)) await attempt(s.title ?? s.visual_name, () => actions["report.setSlicer"]({ name: s.visual_name, clear: true }));
  for (const f of file.filters ?? []) {
    const c = split(f.field);
    if (c) await attempt(f.field, () => actions["report.setFilter"]({ ...c, operator: f.operator, values: f.values, clear: !f.values.length, level: f.scope }));
  }
  for (const s of file.slicers ?? []) {
    const paths = Array.isArray(s.values[0]);
    const range = s.operator === "between" ? { from: s.values[0], to: s.values[1] } : s.operator === ">=" ? { from: s.values[0] } : s.operator === "<=" ? { to: s.values[0] } : undefined;
    await attempt(s.title ?? s.field, () => actions["report.setSlicer"]({ name: s.visual, clear: !s.values.length, ...(paths ? { hierarchy: hierarchyTree(s.values as unknown[][]) } : range ? { range } : { values: s.values }) }));
  }
  return failed;
}
