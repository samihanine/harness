/**
 * Who opens a report: the workspace's "Usage Metrics Report" model, which Power BI makes and refreshes each day (the last
 * 30 days, today excluded). The names of its tables and columns are read from the model, never assumed: Microsoft changes
 * them. The API may refuse this model; it is then read through XMLA (server/pbi/dscmd.ts).
 */
import type { Ref } from "@shared/types";
import { pbi } from "../ms/api";
import { dax } from "./dax";
import { dscmdPath, INSTALL, xmlaRows } from "./dscmd";

export type UsageSchema = { columns: { table: string; name: string }[]; measures: string[] };
type Row = Record<string, unknown>;

const quote = (s: string) => `'${s.replace(/'/g, "''")}'`;
const field = (c: { table: string; name: string }) => `${quote(c.table)}[${c.name.replace(/]/g, "]]")}]`;

/** The usage model of a workspace. */
export async function usageModel(groupId: string): Promise<Ref> {
  const { value } = await pbi<{ value: { id: string; name: string }[] }>(`/groups/${groupId}/datasets`);
  const found = value.filter((d) => /usage metrics/i.test(d.name));
  const d = found.find((x) => /^usage metrics report$/i.test(x.name)) ?? found[0];
  if (!d) throw new Error("This workspace has no usage metrics yet: open the report in Power BI, ⋯ › View usage metrics report once (a contributor of the workspace), which makes them; then ask again.");
  return { id: d.id, groupId };
}

/** The models the API refused: read through XMLA at once. */
const refused = new Set<string>();
export async function usageRows(ref: Ref, query: string, signal?: AbortSignal): Promise<Row[]> {
  let why = "";
  if (!refused.has(ref.id)) {
    try {
      return await dax(ref, query);
    } catch (e) {
      why = e instanceof Error ? e.message : String(e);
      if (!dscmdPath()) throw new Error(`Power BI's API did not read the usage metrics (${why}). They can be read through DAX Studio instead. ${INSTALL}`);
    }
  }
  const rows = await xmlaRows({ ref }, query, signal).catch((e) => Promise.reject(new Error(`${e instanceof Error ? e.message : e}${why ? ` (and the API: ${why})` : ""}`)));
  refused.add(ref.id);
  return rows;
}

const schemas = new Map<string, Promise<UsageSchema>>();
export function usageSchema(ref: Ref, signal?: AbortSignal): Promise<UsageSchema> {
  const known = schemas.get(ref.id);
  if (known) return known;
  const read = (async () => {
    const pick = (r: Row, ...names: string[]) => String(names.map((n) => r[n]).find((v) => v !== undefined && v !== "") ?? "");
    const columns = await usageRows(ref, "EVALUATE SELECTCOLUMNS(INFO.VIEW.COLUMNS(), \"Table\", [Table], \"Name\", [Name])", signal).catch(() => usageRows(ref, "EVALUATE SELECTCOLUMNS(COLUMNSTATISTICS(), \"Table\", [Table Name], \"Name\", [Column Name])", signal));
    const measures = await usageRows(ref, "EVALUATE SELECTCOLUMNS(INFO.VIEW.MEASURES(), \"Name\", [Name])", signal).catch(() => []);
    return { columns: columns.map((r) => ({ table: pick(r, "Table"), name: pick(r, "Name") })).filter((c) => c.table && c.name && !/^RowNumber/i.test(c.name)), measures: measures.map((r) => pick(r, "Name")).filter(Boolean) };
  })();
  schemas.set(ref.id, read);
  read.catch(() => schemas.delete(ref.id));
  return read;
}

export type Part = "total" | "days" | "users" | "pages" | "how" | "opening" | "reports";

/** The queries of what is asked, made of the tables and columns this model has (`missing`: what it cannot say). */
export function usageQueries(s: UsageSchema, o: { report?: string; days: number; parts: Part[] }): { queries: { part: Part; query: string }[]; missing: string[] } {
  const table = (...patterns: RegExp[]) => patterns.map((p) => s.columns.find((c) => p.test(c.table))?.table).find(Boolean);
  const column = (t: string | undefined, ...patterns: RegExp[]) => patterns.map((p) => s.columns.find((c) => c.table === t && p.test(c.name))).find(Boolean);
  const views = table(/^report views$/i, /^report ?(views|opens)/i);
  const pages = table(/^report page views$/i, /page ?views/i);
  const loads = table(/^report load times$/i, /load ?times/i);
  const names = table(/^reports$/i);
  const sections = table(/^report pages$/i);
  const people = table(/^users$/i);
  const id = (t: string | undefined) => column(t, /^report ?(id|guid)$/i);
  const date = (t: string | undefined) => column(t, /^date$/i, /^(creation ?time|time ?stamp)$/i, /date/i);
  const person = column(views, /user ?principal ?name|^upn$|e-?mail/i, /^unique ?user$/i, /^user ?id$/i, /^user/i);
  // Power BI's own measure leaves out the openings it counts twice.
  const measure = s.measures.find((m) => /^report views$/i.test(m));
  const count = measure ? `[${measure}]` : views ? `COUNTROWS(${quote(views)})` : "";
  const within = (t: string | undefined) => {
    const r = id(t), d = date(t);
    return [...(o.report && r ? [`TREATAS({"${o.report}"}, ${field(r)})`] : []), ...(d ? [`FILTER(ALL(${field(d)}), ${field(d)} >= TODAY() - ${o.days})`] : [])];
  };
  const by = (groups: string[], t: string | undefined, values: string[], order: string, top = 60) => `EVALUATE TOPN(${top}, SUMMARIZECOLUMNS(${[...groups, ...within(t), ...values].join(", ")}), ${order.replace(/ (ASC|DESC)$/, ", $1")}) ORDER BY ${order}`;
  const queries: { part: Part; query: string }[] = [];
  const missing: string[] = [];
  const add = (part: Part, query: string | false | undefined, what: string) => (query ? queries.push({ part, query }) : missing.push(what));
  // Without its report's column, the figures would be the whole workspace's.
  const mine = (t: string | undefined) => !!t && (!o.report || !!id(t));
  for (const part of new Set(o.parts)) {
    const d = date(views);
    if (part === "total") add(part, mine(views) && by([], views, [`"Views", ${count}`, ...(person ? [`"Viewers", CALCULATE(DISTINCTCOUNT(${field(person)}))`] : []), ...(d ? [`"First view", CALCULATE(MIN(${field(d)}))`, `"Last view", CALCULATE(MAX(${field(d)}))`] : [])], "[Views] DESC"), "views");
    if (part === "days") add(part, mine(views) && d && by([field(d)], views, [`"Views", ${count}`, ...(person ? [`"Viewers", CALCULATE(DISTINCTCOUNT(${field(person)}))`] : [])], `${field(d)} ASC`, 400), "views by day");
    if (part === "users") {
      const label = column(people, /user ?principal ?name|^upn$|e-?mail/i, /^unique ?user$/i);
      const own = person && !/key$/i.test(person.name) ? person : (label ?? person);
      add(part, mine(views) && own && by([field(own)], views, [`"Views", ${count}`, ...(d ? [`"Last view", CALCULATE(MAX(${field(d)}))`] : [])], "[Views] DESC", 200), "views by person");
    }
    if (part === "how") add(part, mine(views) && [column(views, /^consumption ?method$/i), column(views, /^distribution ?method$/i)].some(Boolean) && by([column(views, /^consumption ?method$/i), column(views, /^distribution ?method$/i)].filter((c) => !!c).map((c) => field(c!)), views, [`"Views", ${count}`], "[Views] DESC"), "views by way of access");
    if (part === "pages") {
      const name = column(sections, /^(section|page) ?name$/i, /display ?name/i), key = column(pages, /^(section|page) ?id$/i);
      add(part, mine(pages) && (name ?? key) && by([field((name ?? key)!), ...(name && key ? [field(key)] : [])], pages, [`"Page views", CALCULATE(COUNTROWS(${quote(pages!)}))`], "[Page views] DESC"), "views by page");
    }
    if (part === "opening") {
      const t = column(loads, /^load ?time/i, /duration/i), browser = column(loads, /^browser$/i, /^client$/i);
      const at = (p: number) => `"P${p * 100}", CALCULATE(PERCENTILEX.INC(${quote(loads!)}, ${field(t!)}, ${p}))`;
      add(part, mine(loads) && t && by(browser ? [field(browser)] : [], loads, [`"Openings", CALCULATE(COUNTROWS(${quote(loads!)}))`, at(0.25), at(0.5), at(0.75)], "[Openings] DESC"), "opening times");
    }
    if (part === "reports") {
      const name = column(names, /^report ?name$/i, /^name$/i), key = id(views);
      add(part, views && (name ?? key) && by([field((name ?? key)!)], views, [`"Views", ${count}`, ...(person ? [`"Viewers", CALCULATE(DISTINCTCOUNT(${field(person)}))`] : [])], "[Views] DESC", 200), "views by report");
    }
  }
  return { queries, missing };
}

export type Access = { name: string; id: string; type: string; right: string; from: "workspace" | "report" | "model" };

/** Who may open it: the workspace's members, and — when the user may read them — the people it or its model is shared with. */
export async function accessOf(groupId: string, reportId: string | undefined, datasetId: string | undefined): Promise<{ list: Access[]; notes: string[] }> {
  type User = { displayName?: string; emailAddress?: string; identifier?: string; principalType?: string } & Record<string, string | undefined>;
  const notes: string[] = [];
  const read = (from: Access["from"], path: string, right: string, why: string) =>
    pbi<{ value: User[] }>(path).then(
      (r) => r.value.map((u) => ({ name: u.displayName ?? "", id: u.emailAddress ?? u.identifier ?? "", type: u.principalType ?? "User", right: u[right] ?? "", from })),
      (e) => (notes.push(`${why} (${e instanceof Error ? e.message.slice(0, 160) : e}).`), [] as Access[]),
    );
  const [members, shared, model] = await Promise.all([
    read("workspace", `/groups/${groupId}/users?$top=1000`, "groupUserAccessRight", "The workspace's members could not be read"),
    reportId ? read("report", `/admin/reports/${reportId}/users`, "reportUserAccessRight", "The people this report alone is shared with need a Fabric administrator") : [],
    datasetId ? read("model", `/groups/${groupId}/datasets/${datasetId}/users`, "datasetUserAccessRight", "The model's own permissions could not be read") : [],
  ]);
  return { list: [...members, ...shared, ...model], notes };
}
