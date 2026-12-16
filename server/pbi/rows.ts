/**
 * A report's PBIR definition as rows (page, visual, visual_field, visual_property, page_property, filter, bookmark,
 * report_measure) and back: `project` reads the files into rows, `generate` writes the files from the rows. What the
 * columns say is what the files get; what they do not say is kept as is (`raw`: the rest of each JSON, and for a
 * visual its original format entries, so an untouched property keeps its exact Power BI expression). Files no row
 * holds (report.json's settings, theme, pictures, version) stay whole in report_part. project ∘ generate gives the
 * same files (scripts/checks/rows.ts).
 *
 * Values and selectors are plain text for the AI: 16, true, #203247, a text, =[Measure] (a measure gives the value),
 * or the expression as JSON; selectors "default", "[Measure]" (a series), "East" (a value of the category / series),
 * "rows:[Measure]" (row by row), or JSON.
 */
import { partText, textPart, type Part } from "./definitions";
import { newName, projection, roleKey, textLiteral, type ReportMeasures } from "./visual-spec";
import type { ModelInfo } from "./model";

type Json = Record<string, any>;
export type PageRow = { id?: number; name: string; display_name: string; position: number; width: number; height: number; hidden: boolean; display_option: string | null; page_type: string | null; raw: string | null };
export type VisualRow = { id?: number; page_id?: number; page_name?: string; name: string | null; type: string; title: string | null; x: number; y: number; z: number; width: number; height: number; tab_order: number | null; hidden: boolean; group_name: string | null; sort: string | null; text: string | null; raw: string | null };
export type FieldRow = { id?: number; visual_id?: number; visual_name?: string; role: string; position: number; field: string; display_name: string | null; active: boolean | null; raw: string | null };
export type PropertyRow = { id?: number; visual_id?: number; visual_name?: string; container: "visual" | "frame"; object: string; selector: string | null; property: string; value: string | null };
export type PagePropertyRow = { id?: number; page_id?: number; page_name?: string; object: string; selector: string | null; property: string; value: string | null };
export type FilterRow = { id?: number; page_id?: number | null; visual_id?: number | null; page_name?: string; visual_name?: string; name: string | null; field: string; operator: string; values: string | null; hidden: boolean; locked: boolean; single: boolean | null; raw: string | null };
export type BookmarkRow = { id?: number; name: string | null; display_name: string; position: number; group_name: string | null; page_name: string | null; hidden_visuals: string | null; visuals: string | null; apply_data: boolean; apply_display: boolean; apply_page: boolean; raw: string | null };
export type MeasureRow = { id?: number; table_name: string; name: string; expression: string; data_type: string; format: string | null; description: string | null };
export type ReportRows = { pages: PageRow[]; visuals: VisualRow[]; fields: FieldRow[]; properties: PropertyRow[]; pageProperties: PagePropertyRow[]; filters: FilterRow[]; bookmarks: BookmarkRow[]; measures: MeasureRow[]; parts: Part[]; theme?: string };

const parse = (p: Part) => JSON.parse(partText(p).replace(/^﻿/, "")) as Json;
const stringify = (v: unknown) => JSON.stringify(v, null, 2);
const omit = (o: Json, keys: string[]) => Object.fromEntries(Object.entries(o).filter(([k]) => !keys.includes(k)));
const rawOf = (o: Json) => (Object.keys(o).length ? JSON.stringify(o) : null);

/* --------------------------------- Fields as text --------------------------------- */

const AGG = ["Sum", "Avg", "Count", "Min", "Max", "CountNonNull", "Median", "StandardDeviation", "Variance"];
const quoted = (t: string) => `'${t.replace(/'/g, "''")}'`;

/** A PBIR field as the AI writes it: 'Table'[Column], [Measure] (report measures and model measures), Sum('T'[C]). */
export function fieldText(f: Json | undefined): string {
  if (!f) return "?";
  if (f.Measure) return `${quoted(f.Measure.Expression?.SourceRef?.Entity ?? "?")}[${f.Measure.Property}]`;
  if (f.Column) return `${quoted(f.Column.Expression?.SourceRef?.Entity ?? "?")}[${f.Column.Property}]`;
  if (f.Aggregation) return `${AGG[f.Aggregation.Function] ?? `Agg${f.Aggregation.Function}`}(${fieldText(f.Aggregation.Expression)})`;
  if (f.HierarchyLevel) {
    const h = f.HierarchyLevel.Expression?.Hierarchy;
    const entity = h?.Expression?.SourceRef?.Entity ?? h?.Expression?.PropertyVariationSource?.Expression?.SourceRef?.Entity ?? "?";
    return `${quoted(entity)}[${h?.Hierarchy ?? "?"}].[${f.HierarchyLevel.Level}]`;
  }
  return JSON.stringify(f);
}

/* --------------------------------- Values as text --------------------------------- */

const literal = (v: string) => {
  if (/^'.*'$/s.test(v)) return v.slice(1, -1).replace(/''/g, "'");
  if (/^-?\d+(\.\d+)?(E[+-]?\d+)?[DLM]$/i.test(v)) return v.slice(0, -1);
  return v;
};

/** A format value's expression as text: a literal plainly, a color as #RRGGBB, a measure as =[Measure], else JSON. */
export function valueText(e: unknown): string | null {
  if (e === null || e === undefined) return null;
  const x = e as Json;
  const lit = x.expr?.Literal?.Value ?? x.solid?.color?.expr?.Literal?.Value;
  if (typeof lit === "string" && Object.keys(x).length === 1 && (x.expr ? Object.keys(x.expr).length === 1 : Object.keys(x.solid).length === 1 && Object.keys(x.solid.color).length === 1)) {
    const v = literal(lit);
    // A literal that would read as another kind of value stays JSON (exact round trip).
    if (lit.startsWith("'") && (/^(true|false|-?\d+(\.\d+)?|=.*|\{.*|\[.*)$/s.test(v) || v === "")) return JSON.stringify(e);
    return v;
  }
  const m = x.expr?.Measure ?? x.solid?.color?.expr?.Measure;
  if (m && Object.keys(x.expr ?? x.solid.color.expr).length === 1) return `=${fieldText({ Measure: m })}`;
  return JSON.stringify(e);
}

/** A value text back to its expression, by the property's kind (format_catalog value_type). */
export function valueExpression(text: string | null, type: string | undefined, field?: (spec: string) => Json): unknown {
  if (text === null) return undefined;
  const t = text.trim();
  if (/^[{[]/.test(t)) {
    try {
      return JSON.parse(t);
    } catch {
      throw new Error(`not valid JSON: ${t.slice(0, 80)}`);
    }
  }
  const lit = (v: string) => ({ expr: { Literal: { Value: v } } });
  if (t.startsWith("=")) {
    if (!field) throw new Error("a measure value needs the report's model");
    const expr = field(t.slice(1));
    return type === "color" ? { solid: { color: { expr } } } : { expr };
  }
  if (type === "color" || /^#[0-9a-f]{3,8}$/i.test(t)) {
    if (!/^#[0-9a-f]{3,8}$/i.test(t)) throw new Error(`a color #RRGGBB, not "${t}"`);
    return { solid: { color: lit(`'${t}'`) } };
  }
  if (type === "boolean" || /^(true|false)$/i.test(t)) {
    if (!/^(true|false)$/i.test(t)) throw new Error(`true or false, not "${t}"`);
    return lit(t.toLowerCase());
  }
  if (type === "integer") {
    if (!/^-?\d+(\.\d+)?$/.test(t)) throw new Error(`a whole number, not "${t}"`);
    return lit(`${Math.round(Number(t))}L`);
  }
  if (type === "number" || (!type && /^-?\d+(\.\d+)?$/.test(t))) {
    if (!/^-?\d+(\.\d+)?$/.test(t)) throw new Error(`a number, not "${t}"`);
    return lit(`${t}D`);
  }
  if (type?.includes("|")) {
    const allowed = type.split("|");
    const v = allowed.find((a) => a.toLowerCase() === t.toLowerCase());
    if (!v) throw new Error(`one of ${allowed.join(", ")}, not "${t}"`);
    return allowed.every((a) => /^\d+$/.test(a)) ? lit(`${v}D`) : textLiteral(v);
  }
  return textLiteral(t);
}

/* --------------------------------- Selectors as text --------------------------------- */

type Projection = { field: Json; queryRef: string };
const projectionsOf = (v: Json): Projection[] => Object.values<Json>(v?.visual?.query?.queryState ?? {}).flatMap((r) => r.projections ?? []);

/** A selector as text (see the header), JSON when it is none of the plain kinds. */
export function selectorText(sel: Json | undefined, v: Json): string | null {
  if (!sel) return null;
  const keys = Object.keys(sel);
  if (keys.length === 1 && sel.id) return sel.id;
  const byRef = (ref: string) => {
    const p = projectionsOf(v).find((x) => x.queryRef === ref);
    return p?.field?.Measure ? `[${p.field.Measure.Property}]` : undefined;
  };
  if (keys.length === 1 && sel.metadata) return byRef(sel.metadata) ?? JSON.stringify(sel);
  if (keys.length === 2 && sel.metadata && sel.data?.length === 1 && sel.data[0].dataViewWildcard?.matchingOption === 1) {
    const m = byRef(sel.metadata);
    if (m) return `rows:${m}`;
  }
  if (keys.length === 1 && sel.data?.length === 1) {
    const c = sel.data[0].scopeId?.Comparison;
    const lit = c?.Right?.Literal?.Value;
    if (c && c.ComparisonKind === 0 && typeof lit === "string" && c.Left?.Column) {
      const text = literal(lit);
      const first = ["Series", "Category", "Rows", "Columns"].flatMap((r) => v?.visual?.query?.queryState?.[r]?.projections ?? []).find((p: Json) => p.field?.Column)?.field.Column;
      if (first && JSON.stringify(first) === JSON.stringify(c.Left.Column) && !/^(default|rows:|\[|\{)/.test(text) && JSON.stringify(selectorFromText(text, v)) === JSON.stringify(sel)) return text;
    }
  }
  return JSON.stringify(sel);
}

/** A selector text back to Power BI's selector. */
export function selectorFromText(text: string | null, v: Json): Json | undefined {
  if (!text) return undefined;
  const t = text.trim();
  if (t.startsWith("{")) return JSON.parse(t);
  if (/^(default|hover|press|selected|disabled)$/.test(t)) return { id: t };
  const all = projectionsOf(v);
  const measure = (name: string) => {
    const p = all.find((x) => x.field?.Measure?.Property?.toLowerCase() === name.toLowerCase() || String(x.queryRef).toLowerCase().endsWith(`.${name.toLowerCase()}`));
    if (!p) throw new Error(`no measure [${name}] in this visual (its fields: ${all.map((x) => fieldText(x.field)).join(", ") || "none"})`);
    return p.queryRef;
  };
  const rows = t.match(/^rows:\s*\[(.+)\]$/);
  if (rows) return { data: [{ dataViewWildcard: { matchingOption: 1 } }], metadata: measure(rows[1]) };
  const m = t.match(/^\[(.+)\]$/) ?? t.match(/^'?[^'[]+'?\[(.+)\]$/);
  if (m) return { metadata: measure(m[1]) };
  const state = v?.visual?.query?.queryState ?? {};
  const column = ["Series", "Category", "Rows", "Columns"].flatMap((r) => state[r]?.projections ?? []).find((p: Json) => p.field?.Column)?.field.Column;
  if (!column) throw new Error(`selector "${t}": this visual has no series or category column to pick a value of (a measure's series: "[Measure]")`);
  const value = /^-?\d+$/.test(t) ? { Literal: { Value: `${t}L` } } : { Literal: { Value: `'${t.replace(/'/g, "''")}'` } };
  return { data: [{ scopeId: { Comparison: { ComparisonKind: 0, Left: { Column: column }, Right: value } } }] };
}

/* --------------------------------- Filters as text --------------------------------- */

const COMPARE = ["=", ">", ">=", "<", "<="];
const valueOf = (x: Json): unknown => {
  const v = x?.Literal?.Value;
  if (typeof v !== "string") return undefined;
  if (/^'.*'$/s.test(v)) return v.slice(1, -1).replace(/''/g, "'");
  if (/^datetime'(.*)'$/.test(v)) return v.match(/^datetime'(.*)'$/)![1].slice(0, 10);
  if (/^-?\d+(\.\d+)?[LDM]$/.test(v)) return Number(v.slice(0, -1));
  if (v === "true" || v === "false") return v === "true";
  if (v === "null") return null;
  return v;
};

/** A filter's condition as operator and values; undefined when these cannot say it (kept as "custom"). */
function conditionOf(f: Json): { operator: string; values: unknown[] } | undefined {
  if (f.type === "TopN") {
    const sub = f.filter?.From?.find((x: Json) => x.Expression?.Subquery)?.Expression.Subquery.Query;
    const by = sub?.OrderBy?.[0];
    if (!sub || !by) return undefined;
    const source = (e: Json): Json => JSON.parse(JSON.stringify(e).replace(/"SourceRef":\{"Source":"(\w+)"\}/g, (_, s) => `"SourceRef":{"Entity":${JSON.stringify(sub.From.find((x: Json) => x.Name === s)?.Entity ?? s)}}`));
    return { operator: by.Direction === 1 ? "bottom" : "top", values: [sub.Top, fieldText(source(by.Expression))] };
  }
  const where = f.filter?.Where;
  if (!where) return { operator: "in", values: [] };
  if (where.length !== 1) return undefined;
  const c = where[0].Condition;
  const inOf = (x: Json) => (x.In && x.In.Expressions?.length === 1 && x.In.Values ? x.In.Values.map((row: Json[]) => valueOf(row[0])) : undefined);
  if (c.In) {
    const values = inOf(c);
    return values && values.every((x: unknown) => x !== undefined) ? { operator: "in", values } : undefined;
  }
  if (c.Not?.Expression?.In) {
    const values = inOf(c.Not.Expression);
    return values && values.every((x: unknown) => x !== undefined) ? { operator: "not in", values } : undefined;
  }
  const comparison = (x: Json) => (x?.Comparison && valueOf(x.Comparison.Right) !== undefined ? { op: COMPARE[x.Comparison.ComparisonKind], value: valueOf(x.Comparison.Right) } : undefined);
  const one = comparison(c);
  if (one?.op) return { operator: one.op, values: [one.value] };
  if (c.And) {
    const a = comparison(c.And.Left);
    const b = comparison(c.And.Right);
    if (a?.op === ">=" && b?.op === "<=") return { operator: "between", values: [a.value, b.value] };
  }
  if (c.Contains && valueOf(c.Contains.Right) !== undefined) return { operator: "contains", values: [valueOf(c.Contains.Right)] };
  if (c.Not?.Expression?.Contains && valueOf(c.Not.Expression.Contains.Right) !== undefined) return { operator: "not contains", values: [valueOf(c.Not.Expression.Contains.Right)] };
  if (c.StartsWith && valueOf(c.StartsWith.Right) !== undefined) return { operator: "starts with", values: [valueOf(c.StartsWith.Right)] };
  return undefined;
}

/** A readable description of a condition these columns cannot say. */
function describe(f: Json) {
  return JSON.stringify(f.filter?.Where ?? f.filter ?? {}).replace(/"(Expression|SourceRef|Source|Property|Condition)":/g, "").slice(0, 300);
}

export const FILTER_OPERATORS = ["in", "not in", "=", "<>", ">", ">=", "<", "<=", "between", "contains", "not contains", "starts with", "is blank", "is not blank", "top", "bottom", "custom"];

/** The value written for a column: text in quotes, numbers with their kind, dates as datetime. */
function lit(v: unknown, type?: string) {
  if (v === null) return { Literal: { Value: "null" } };
  const t = (type ?? "").toLowerCase();
  if (typeof v === "boolean" || t === "boolean") return { Literal: { Value: String(v === true || v === "true") } };
  if (/date/.test(t) && typeof v === "string") return { Literal: { Value: `datetime'${v.length === 10 ? `${v}T00:00:00` : v}'` } };
  if (typeof v === "number" || /int64|double|decimal|number/.test(t)) {
    const n = Number(v);
    return { Literal: { Value: Number.isInteger(n) && !/double|decimal/.test(t) ? `${n}L` : `${n}D` } };
  }
  return { Literal: { Value: `'${String(v).replace(/'/g, "''")}'` } };
}

/** A filter written from its columns (a Categorical / Advanced / TopN filter as Power BI writes them). */
export function filterJson(r: FilterRow, field: Json, columnType: string | undefined, by?: Json): Json {
  const values: unknown[] = r.values ? JSON.parse(r.values) : [];
  const op = r.operator.toLowerCase();
  const entity = (field.Column ?? field.Measure ?? field.Aggregation?.Expression?.Column)?.Expression?.SourceRef?.Entity ?? "t";
  const from = [{ Name: "t", Entity: entity, Type: 0 }];
  const ref = JSON.parse(JSON.stringify(field).replace(/"SourceRef":\{"Entity":"[^"]*"\}/, '"SourceRef":{"Source":"t"}'));
  const cmp = (kind: number, v: unknown) => ({ Comparison: { ComparisonKind: kind, Left: ref, Right: lit(v, columnType) } });
  let condition: Json | undefined;
  let type = "Advanced";
  if (op === "in" || op === "not in") {
    type = "Categorical";
    if (!values.length) return { name: r.name ?? newName(), field, type };
    const inC = { In: { Expressions: [ref], Values: values.map((v) => [lit(v, columnType)]) } };
    condition = op === "in" ? inC : { Not: { Expression: inC } };
  } else if (["=", ">", ">=", "<", "<="].includes(op)) condition = cmp(COMPARE.indexOf(op), values[0]);
  else if (op === "<>") condition = { Not: { Expression: cmp(0, values[0]) } };
  else if (op === "between") condition = { And: { Left: cmp(2, values[0]), Right: cmp(4, values[1]) } };
  else if (op === "contains" || op === "not contains") {
    const c = { Contains: { Left: ref, Right: lit(String(values[0])) } };
    condition = op === "contains" ? c : { Not: { Expression: c } };
  } else if (op === "starts with") condition = { StartsWith: { Left: ref, Right: lit(String(values[0])) } };
  else if (op === "is blank" || op === "is not blank") {
    const c = { Comparison: { ComparisonKind: 0, Left: ref, Right: { Literal: { Value: "null" } } } };
    condition = op === "is blank" ? c : { Not: { Expression: c } };
  } else if (op === "top" || op === "bottom") {
    if (!by) throw new Error(`a ${op} filter needs values [count, "[Measure]"]`);
    const byEntity = (by.Measure ?? by.Column ?? by.Aggregation?.Expression?.Column)?.Expression?.SourceRef;
    const withSource = (x: Json, s: string) => JSON.parse(JSON.stringify(x).replace(/"SourceRef":\{[^}]*\}/, `"SourceRef":{"Source":"${s}"}`));
    const sub = [{ Name: "i", Entity: entity, Type: 0 }, ...(byEntity?.Entity && byEntity.Entity !== entity ? [{ Name: "o", Entity: byEntity.Entity, Type: 0, ...(byEntity.Schema && { Schema: byEntity.Schema }) }] : [])];
    return {
      name: r.name ?? newName(),
      field,
      type: "TopN",
      filter: {
        Version: 2,
        From: [
          { Name: "subquery", Expression: { Subquery: { Query: { Version: 2, From: sub, Select: [{ ...withSource(field, "i"), Name: "field" }], OrderBy: [{ Direction: op === "bottom" ? 1 : 2, Expression: withSource(by, sub.length > 1 ? "o" : "i") }], Top: Number(values[0]) } } }, Type: 2 },
          { Name: "t", Entity: entity, Type: 0 },
        ],
        Where: [{ Condition: { In: { Expressions: [ref], Table: { SourceRef: { Source: "subquery" } } } } }],
      },
    };
  } else throw new Error(`unknown operator "${r.operator}" (${FILTER_OPERATORS.join(", ")})`);
  return { name: r.name ?? newName(), field, type, filter: { Version: 2, From: from, Where: [{ Condition: condition }] } };
}

function filterRows(config: Json | undefined, at: { page_name?: string; visual_name?: string }): FilterRow[] {
  return (config?.filters ?? []).map((f: Json) => {
    const c = conditionOf(f);
    return {
      ...at,
      name: f.name ?? null,
      field: fieldText(f.field),
      operator: c?.operator ?? "custom",
      values: c ? JSON.stringify(c.values) : JSON.stringify([describe(f)]),
      hidden: !!f.isHiddenInViewMode,
      locked: !!f.isLockedInViewMode,
      single: f.requireSingleSelect ?? null,
      raw: JSON.stringify(f),
    };
  });
}

/* ------------------------------------ Project ------------------------------------ */

const titleEntry = (v: Json) => (v.visual?.visualContainerObjects?.title ?? []).find((e: Json) => !e.selector);
const paragraphsText = (p: Json[] | undefined) => (p ?? []).map((x) => (x.textRuns ?? []).map((r: Json) => r.value ?? "").join("")).join("\n");

/** Rows of a report's PBIR files (parts already in PBIR: the old format converted by legacy.ts). */
export function project(parts: Part[]): ReportRows {
  const byPath = new Map(parts.map((p) => [p.path, p]));
  const pagesMeta = byPath.get("definition/pages/pages.json") ? parse(byPath.get("definition/pages/pages.json")!) : {};
  const order: string[] = pagesMeta.pageOrder ?? [];
  const out: ReportRows = { pages: [], visuals: [], fields: [], properties: [], pageProperties: [], filters: [], bookmarks: [], measures: [], parts: [] };
  const held = new Set<string>();
  const pageJsons = parts.filter((p) => /^definition\/pages\/[^/]+\/page\.json$/.test(p.path)).map((p) => (held.add(p.path), parse(p)));
  pageJsons.sort((a, b) => (order.indexOf(a.name) + 1 || 999) - (order.indexOf(b.name) + 1 || 999));
  pageJsons.forEach((page, position) => {
    out.pages.push({
      name: page.name,
      display_name: page.displayName ?? page.name,
      position,
      width: page.width ?? 1280,
      height: page.height ?? 720,
      hidden: page.visibility === "HiddenInViewMode",
      display_option: page.displayOption ?? null,
      page_type: page.type ?? null,
      raw: rawOf({ ...(page.$schema ? {} : { $schema: null }), ...omit(page, ["name", "displayName", "width", "height", "visibility", "displayOption", "type", "objects", "filterConfig"]), ...(page.filterConfig ? { filterConfig: page.filterConfig.filters?.length ? omit(page.filterConfig, ["filters"]) : page.filterConfig } : {}), ...(page.objects ? { _objects: page.objects } : {}) }),
    });
    for (const [object, entries] of Object.entries<Json[]>(page.objects ?? {}))
      for (const e of entries) for (const [property, value] of Object.entries<unknown>(e.properties ?? {})) out.pageProperties.push({ page_name: page.name, object, selector: e.selector ? JSON.stringify(e.selector) : null, property, value: valueText(value) });
    out.filters.push(...filterRows(page.filterConfig, { page_name: page.name }));
    const visuals = parts.filter((p) => p.path.startsWith(`definition/pages/${page.name}/visuals/`) && p.path.endsWith("/visual.json"));
    for (const vp of visuals) {
      held.add(vp.path);
      const v = parse(vp);
      const title = titleEntry(v)?.properties?.text;
      const titleText = title ? valueText(title) : null;
      const sort = v.visual?.query?.sortDefinition?.sort?.map((s: Json) => `${fieldText(s.field)} ${s.direction === "Descending" ? "desc" : "asc"}`).join(", ") ?? null;
      const paragraphs = v.visual?.visualType === "textbox" ? v.visual?.objects?.general?.find((e: Json) => !e.selector)?.properties?.paragraphs : undefined;
      // Kept apart: the visual's own JSON without what the columns and the other rows hold.
      const visualRest = v.visual ? omit(v.visual, ["visualType", "query", "objects", "visualContainerObjects"]) : undefined;
      const queryRest = v.visual?.query ? omit(v.visual.query, ["queryState", "sortDefinition"]) : undefined;
      out.visuals.push({
        page_name: page.name,
        name: v.name,
        type: v.visual?.visualType ?? (v.visualGroup ? "group" : "unknown"),
        title: titleText && !titleText.startsWith("{") ? titleText : null,
        x: v.position?.x ?? 0,
        y: v.position?.y ?? 0,
        z: v.position?.z ?? 0,
        width: v.position?.width ?? 0,
        height: v.position?.height ?? 0,
        tab_order: v.position?.tabOrder ?? null,
        hidden: !!v.isHidden,
        group_name: v.parentGroupName ?? null,
        sort,
        text: paragraphs ? paragraphsText(paragraphs) : null,
        raw: rawOf({
          ...omit(v, ["name", "position", "visual", "isHidden", "parentGroupName", "filterConfig"]),
          ...(v.position ? { position: omit(v.position, ["x", "y", "z", "width", "height", "tabOrder"]) } : {}),
          ...(visualRest ? { visual: visualRest } : {}),
          ...(queryRest && Object.keys(queryRest).length ? { query: queryRest } : {}),
          ...(v.visual?.query?.sortDefinition ? { sortDefinition: v.visual.query.sortDefinition } : {}),
          ...(v.filterConfig ? { filterConfig: v.filterConfig.filters?.length ? omit(v.filterConfig, ["filters"]) : v.filterConfig } : {}),
          _objects: { visual: v.visual?.objects ?? {}, frame: v.visual?.visualContainerObjects ?? {} },
          ...(v.visual?.query?.queryState ? { _roles: Object.fromEntries(Object.entries<Json>(v.visual.query.queryState).map(([role, s]) => [role, omit(s, ["projections"])])) } : {}),
        }),
      });
      for (const [role, s] of Object.entries<Json>(v.visual?.query?.queryState ?? {}))
        (s.projections ?? []).forEach((p: Json, position: number) =>
          out.fields.push({ visual_name: v.name, role: role === "Rows" && !["pivotTable", "tableEx", "matrix"].includes(v.visual?.visualType) ? (["Category"].some((r) => v.visual.query.queryState[r]) ? "SmallMultiples" : "Rows") : role, position, field: fieldText(p.field), display_name: p.displayName ?? null, active: p.active ?? null, raw: JSON.stringify(p) }),
        );
      for (const container of ["visual", "frame"] as const)
        for (const [object, entries] of Object.entries<Json[]>((container === "visual" ? v.visual?.objects : v.visual?.visualContainerObjects) ?? {}))
          for (const e of entries) {
            const selector = selectorText(e.selector, v);
            for (const [property, value] of Object.entries<unknown>(e.properties ?? {})) {
              // The title's text and a text box's paragraphs are columns of the visual.
              if (container === "frame" && object === "title" && !e.selector && property === "text" && titleText && !titleText.startsWith("{")) continue;
              out.properties.push({ visual_name: v.name, container, object, selector, property, value: valueText(value) });
            }
          }
      out.filters.push(...filterRows(v.filterConfig, { page_name: page.name, visual_name: v.name }));
    }
  });
  // Report filters and measures.
  const reportPart = byPath.get("definition/report.json");
  if (reportPart) out.filters.push(...filterRows(parse(reportPart).filterConfig, {}));
  const ext = byPath.get("definition/reportExtensions.json");
  if (ext) {
    held.add(ext.path);
    for (const e of parse(ext).entities ?? []) for (const m of e.measures ?? []) out.measures.push({ table_name: e.name, name: m.name, expression: m.expression ?? "", data_type: /text|string/i.test(String(m.dataType)) ? "text" : "number", format: m.formatString ?? null, description: m.description ?? null });
  }
  // Bookmarks: each file, their order and groups from bookmarks.json.
  const meta = byPath.get("definition/bookmarks/bookmarks.json") ? parse(byPath.get("definition/bookmarks/bookmarks.json")!) : { items: [] };
  const groupOf = new Map<string, string>();
  const orderOf: string[] = [];
  for (const item of meta.items ?? []) {
    if (item.children) for (const c of item.children) (groupOf.set(c, item.displayName ?? item.name), orderOf.push(c));
    else orderOf.push(item.name);
  }
  if (byPath.has("definition/bookmarks/bookmarks.json")) held.add("definition/bookmarks/bookmarks.json");
  const bookmarks = parts.filter((p) => /^definition\/bookmarks\/[^/]+\.bookmark\.json$/.test(p.path)).map((p) => (held.add(p.path), parse(p)));
  bookmarks.sort((a, b) => (orderOf.indexOf(a.name) + 1 || 999) - (orderOf.indexOf(b.name) + 1 || 999));
  bookmarks.forEach((b, position) => {
    const page = b.explorationState?.activeSection ?? null;
    const containers = b.explorationState?.sections?.[page]?.visualContainers ?? {};
    const hidden = Object.entries<Json>(containers).filter(([, c]) => c.singleVisual?.display?.mode === "hidden" || c.singleVisualGroup?.display?.mode === "hidden").map(([n]) => n);
    out.bookmarks.push({
      name: b.name,
      display_name: b.displayName ?? b.name,
      position,
      group_name: groupOf.get(b.name) ?? null,
      page_name: page,
      hidden_visuals: hidden.join(", ") || null,
      visuals: b.options?.targetVisualNames?.join(", ") || null,
      apply_data: !b.options?.suppressData,
      apply_display: !b.options?.suppressDisplay,
      apply_page: !b.options?.suppressActiveSection,
      raw: JSON.stringify({ ...b, _groups: meta.items?.filter((i: Json) => i.children?.includes(b.name)).map((i: Json) => omit(i, ["children"])) }),
    });
  });
  out.parts = parts.filter((p) => !held.has(p.path));
  const report = reportPart ? parse(reportPart) : {};
  out.theme = report.themeCollection?.customTheme?.name ?? report.themeCollection?.baseTheme?.name;
  return out;
}

/* ------------------------------------ Generate ------------------------------------ */

export type FieldResolver = { field: (spec: string) => Json; columnType: (field: Json) => string | undefined; valueType: (visualType: string, object: string, property: string) => string | undefined };

/** A resolver from the model (columns, measures) and the report's own measures. */
export function resolverOf(info: ModelInfo | undefined, ext: ReportMeasures, catalog: (visualType: string, object: string, property: string) => string | undefined): FieldResolver {
  return {
    field: (spec) => projection(spec, info, ext).field as Json,
    columnType: (f) => {
      const c = f.Column ?? f.Aggregation?.Expression?.Column;
      if (!c) return undefined;
      return info?.tables.find((t) => t.name === c.Expression?.SourceRef?.Entity)?.columns.find((x) => x.name === c.Property)?.type;
    },
    valueType: catalog,
  };
}

const sortedBy = <T extends { position: number }>(list: T[]) => [...list].sort((a, b) => a.position - b.position);

/** A projection for a field row: its original one when the field is unchanged, else built (checked) from the text. */
function projectionOf(f: FieldRow, r: FieldResolver): Json {
  const raw = f.raw ? (JSON.parse(f.raw) as Json) : undefined;
  let p: Json;
  if (raw && fieldText(raw.field) === f.field) p = { ...raw };
  else {
    const field = r.field(f.field);
    const queryRef = fieldText(field).replace(/^'([^']+)'\[(.+)\]$/, "$1.$2").replace(/^(\w+)\('([^']+)'\[(.+)\]\)$/, "$1($2.$3)");
    const name = field.Measure?.Property ?? field.Column?.Property ?? field.Aggregation?.Expression?.Column?.Property ?? f.field;
    p = { field, queryRef, nativeQueryRef: field.Aggregation ? `${AGG[field.Aggregation.Function] ?? "Sum"} of ${name}` : name };
  }
  if (f.display_name) p.displayName = f.display_name;
  else delete p.displayName;
  if (f.active === null || f.active === undefined) delete p.active;
  else p.active = !!f.active;
  return p;
}

/** The sort definition from "field desc, field2 asc" (the original kept when unchanged). */
function sortOf(text: string | null, raw: Json, r: FieldResolver) {
  if (!text) return undefined;
  const original = raw.sortDefinition;
  const originalText = original?.sort?.map((s: Json) => `${fieldText(s.field)} ${s.direction === "Descending" ? "desc" : "asc"}`).join(", ");
  if (original && originalText === text) return original;
  const sort = text.split(/,(?![^[]*\])/).map((part) => {
    const m = part.trim().match(/^(.*?)\s+(asc|desc|ascending|descending)$/i);
    const field = r.field((m ? m[1] : part).trim());
    return { field, direction: m && /^desc/i.test(m[2]) ? "Descending" : "Ascending" };
  });
  return { sort, isDefaultSort: false };
}

/** A visual's format objects from its property rows; untouched values keep their original expression. */
function objectsOf(container: "visual" | "frame", props: PropertyRow[], v: Json, original: Json, r: FieldResolver, type: string) {
  const out: Record<string, Json[]> = {};
  const errors: string[] = [];
  const originalEntries = (original?.[container] ?? {}) as Record<string, Json[]>;
  for (const p of props.filter((x) => x.container === container)) {
    const list = (out[p.object] ??= []);
    let selector: Json | undefined;
    try {
      const was = (originalEntries[p.object] ?? []).find((e) => selectorText(e.selector, v) === p.selector);
      selector = was ? was.selector : selectorFromText(p.selector, v);
    } catch (e) {
      errors.push(`${p.object}${p.selector ? `:${p.selector}` : ""}: ${(e as Error).message}`);
      continue;
    }
    let entry = list.find((e) => JSON.stringify(e.selector ?? null) === JSON.stringify(selector ?? null));
    if (!entry) list.push((entry = { properties: {}, ...(selector ? { selector } : {}) }));
    const originalEntry = (originalEntries[p.object] ?? []).find((e) => JSON.stringify(e.selector ?? null) === JSON.stringify(selector ?? null));
    const originalValue = originalEntry?.properties?.[p.property];
    try {
      entry.properties[p.property] = originalValue !== undefined && valueText(originalValue) === p.value ? originalValue : valueExpression(p.value, r.valueType(type, p.object, p.property), r.field);
    } catch (e) {
      errors.push(`${p.object}.${p.property}: ${(e as Error).message}`);
    }
  }
  // Entries without properties (a selector kept for Power BI) have no rows: kept as they were.
  for (const [object, was] of Object.entries(originalEntries))
    for (const e of was)
      if (!Object.keys(e.properties ?? {}).length && !(out[object] ?? []).some((x) => JSON.stringify(x.selector ?? null) === JSON.stringify(e.selector ?? null))) (out[object] ??= []).push(e);
  // Entries in their original order first (Power BI keeps the general entry before the selected ones).
  for (const [object, list] of Object.entries(out)) {
    const was = originalEntries[object] ?? [];
    list.sort((a, b) => {
      const ia = was.findIndex((e) => JSON.stringify(e.selector ?? null) === JSON.stringify(a.selector ?? null));
      const ib = was.findIndex((e) => JSON.stringify(e.selector ?? null) === JSON.stringify(b.selector ?? null));
      return (ia < 0 ? 999 : ia) - (ib < 0 ? 999 : ib);
    });
  }
  return { objects: out, errors };
}

/** A filter's JSON: the original when its columns are unchanged, else written from them. */
function filterOf(f: FilterRow, r: FieldResolver): Json {
  const raw = f.raw ? (JSON.parse(f.raw) as Json) : undefined;
  const flags = (j: Json) => {
    const o = { ...j };
    if (f.hidden) o.isHiddenInViewMode = true;
    else delete o.isHiddenInViewMode;
    if (f.locked) o.isLockedInViewMode = true;
    else delete o.isLockedInViewMode;
    if (f.single === null || f.single === undefined) delete o.requireSingleSelect;
    else o.requireSingleSelect = !!f.single;
    return o;
  };
  if (raw) {
    const c = conditionOf(raw);
    const same = fieldText(raw.field) === f.field && (f.operator === "custom" || (c && c.operator === f.operator && JSON.stringify(c.values) === (f.values ?? "[]")));
    if (same) return flags(raw);
  }
  if (f.operator === "custom") throw new Error(`filter on ${f.field}: "custom" keeps a filter read from Power BI; write it with another operator`);
  const field = r.field(f.field);
  const values: unknown[] = f.values ? JSON.parse(f.values) : [];
  const by = f.operator === "top" || f.operator === "bottom" ? r.field(String(values[1] ?? "")) : undefined;
  const json = filterJson(f, field, r.columnType(field), by);
  return flags({ ...(raw ? omit(raw, ["field", "filter", "type", "name"]) : {}), ...json, ...(raw?.name ? { name: raw.name } : {}) });
}

/** A text box's paragraphs from its text: the first run's style and the alignment kept, one paragraph per line. */
function paragraphsFrom(text: string, old: Json[] | undefined) {
  const style = old?.[0]?.textRuns?.[0]?.textStyle;
  const align = old?.[0]?.horizontalTextAlignment;
  return text.split("\n").map((line) => ({ textRuns: [{ value: line, ...(style ? { textStyle: style } : {}) }], ...(align ? { horizontalTextAlignment: align } : {}) }));
}

export type GenerateResult = { parts: Part[]; errors: string[] };

/** The report's PBIR files from its rows (and the parts no row holds). Errors list every row that cannot be written. */
export function generate(rows: ReportRows, r: FieldResolver): GenerateResult {
  const errors: string[] = [];
  const parts: Part[] = [...rows.parts.filter((p) => p.path !== "definition/pages/pages.json" && p.path !== "definition/report.json")];
  const pages = sortedBy(rows.pages);
  const visualsOf = (p: PageRow) => rows.visuals.filter((v) => (p.id !== undefined ? v.page_id === p.id : v.page_name === p.name));
  const at = <T extends { visual_id?: number | null; visual_name?: string | null }>(list: T[], v: VisualRow) => list.filter((x) => (v.id !== undefined ? x.visual_id === v.id : x.visual_name === v.name));
  for (const p of pages) {
    const raw = p.raw ? (JSON.parse(p.raw) as Json) : {};
    const props = rows.pageProperties.filter((x) => (p.id !== undefined ? x.page_id === p.id : x.page_name === p.name));
    const objects: Record<string, Json[]> = {};
    for (const x of props) {
      const list = (objects[x.object] ??= []);
      const selector = x.selector ? JSON.parse(x.selector) : undefined;
      let entry = list.find((e) => JSON.stringify(e.selector ?? null) === JSON.stringify(selector ?? null));
      if (!entry) list.push((entry = { properties: {}, ...(selector ? { selector } : {}) }));
      const was = (raw._objects?.[x.object] ?? []).find((e: Json) => JSON.stringify(e.selector ?? null) === JSON.stringify(selector ?? null))?.properties?.[x.property];
      try {
        entry.properties[x.property] = was !== undefined && valueText(was) === x.value ? was : valueExpression(x.value, x.object === "background" || x.object === "outspace" ? (x.property === "color" ? "color" : x.property === "transparency" ? "number" : undefined) : undefined, r.field);
      } catch (e) {
        errors.push(`page "${p.display_name}" ${x.object}.${x.property}: ${(e as Error).message}`);
      }
    }
    const filters: Json[] = [];
    for (const f of rows.filters.filter((x) => (p.id !== undefined ? x.page_id === p.id : x.page_name === p.name) && !(x.visual_id ?? x.visual_name)))
      try {
        filters.push(filterOf(f, r));
      } catch (e) {
        errors.push(`page "${p.display_name}" ${(e as Error).message}`);
      }
    const { _objects, filterConfig, $schema, ...rest } = raw;
    const page: Json = {
      $schema: $schema === null ? undefined : $schema ?? "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.0.0/schema.json",
      name: p.name,
      displayName: p.display_name,
      ...(p.display_option ? { displayOption: p.display_option } : {}),
      height: p.height,
      width: p.width,
      ...rest,
      ...(p.page_type ? { type: p.page_type } : {}),
      ...(Object.keys(objects).length ? { objects } : {}),
      ...(filters.length || filterConfig ? { filterConfig: { ...(filterConfig ?? {}), ...(filters.length ? { filters } : {}) } } : {}),
      ...(p.hidden ? { visibility: "HiddenInViewMode" } : {}),
    };
    parts.push(textPart(`definition/pages/${p.name}/page.json`, stringify(page)));
    for (const v of visualsOf(p)) {
      const raw = v.raw ? (JSON.parse(v.raw) as Json) : {};
      const name = v.name ?? newName();
      const fields = at(rows.fields, v);
      const props = at(rows.properties, v);
      const label = `visual ${v.title ? `"${v.title}"` : name} (${v.type})`;
      const json: Json = { $schema: v.raw ? raw.$schema : "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.0.0/schema.json", name };
      json.position = { x: v.x, y: v.y, z: v.z, height: v.height, width: v.width, ...(v.tab_order !== null && v.tab_order !== undefined ? { tabOrder: v.tab_order } : {}), ...(raw.position ?? {}) };
      if (v.type === "group") {
        Object.assign(json, omit(raw, ["$schema", "position", "_objects", "_roles", "query", "sortDefinition", "filterConfig", "visual"]));
      } else {
        const visual: Json = { visualType: v.type };
        // Fields by role, in order; each role's own settings kept.
        const queryState: Record<string, Json> = {};
        for (const f of sortedBy(fields)) {
          try {
            const key = roleKey(f.role);
            (queryState[key] ??= { ...(raw._roles?.[key] ?? {}), projections: [] }).projections.push(projectionOf(f, r));
          } catch (e) {
            errors.push(`${label} field ${f.field}: ${(e as Error).message}`);
          }
        }
        // The projection a selector refers to must be in the visual: selectors are resolved on the visual as written.
        const shape = { visual: { query: { queryState } } };
        const original = raw._objects ?? {};
        const objects = objectsOf("visual", props, shape, original, r, v.type);
        const frame = objectsOf("frame", props, shape, original, r, v.type);
        errors.push(...objects.errors.map((e) => `${label} ${e}`), ...frame.errors.map((e) => `${label} ${e}`));
        if (v.title) {
          const list = (frame.objects.title ??= []);
          let general = list.find((e) => !e.selector);
          if (!general) list.unshift((general = { properties: {} }));
          const wasTitle = (original.frame?.title ?? []).find((e: Json) => !e.selector)?.properties?.text;
          general.properties.text = wasTitle && valueText(wasTitle) === v.title ? wasTitle : textLiteral(v.title);
        }
        if (v.type === "textbox" && v.text !== null) {
          const list = (objects.objects.general ??= []);
          let general = list.find((e) => !e.selector);
          if (!general) list.unshift((general = { properties: {} }));
          const old = general.properties.paragraphs ?? (original.visual?.general ?? []).find((e: Json) => !e.selector)?.properties?.paragraphs;
          if (paragraphsText(old) !== v.text) general.properties.paragraphs = paragraphsFrom(v.text, old);
          else if (old) general.properties.paragraphs = old;
        }
        let sortDefinition: Json | undefined;
        try {
          sortDefinition = sortOf(v.sort, raw, r);
        } catch (e) {
          errors.push(`${label} sort: ${(e as Error).message}`);
        }
        if (Object.keys(queryState).length || raw.query || sortDefinition) visual.query = { ...(Object.keys(queryState).length ? { queryState } : {}), ...(sortDefinition ? { sortDefinition } : {}), ...(raw.query ?? {}) };
        if (Object.keys(objects.objects).length) visual.objects = objects.objects;
        if (Object.keys(frame.objects).length) visual.visualContainerObjects = frame.objects;
        Object.assign(visual, raw.visual ?? {});
        json.visual = visual;
        Object.assign(json, omit(raw, ["$schema", "position", "_objects", "_roles", "query", "sortDefinition", "filterConfig", "visual"]));
      }
      const filters: Json[] = [];
      for (const f of at(rows.filters, v))
        try {
          filters.push(filterOf(f, r));
        } catch (e) {
          errors.push(`${label} ${(e as Error).message}`);
        }
      if (filters.length || raw.filterConfig) json.filterConfig = { ...(raw.filterConfig ?? {}), ...(filters.length ? { filters } : {}) };
      if (v.group_name) json.parentGroupName = v.group_name;
      if (v.hidden) json.isHidden = true;
      parts.push(textPart(`definition/pages/${p.name}/visuals/${name}/visual.json`, stringify(json)));
    }
  }
  // pages.json: the order of the pages (the active page kept when it still exists).
  const metaPart = rows.parts.find((p) => p.path === "definition/pages/pages.json");
  const meta = metaPart ? parse(metaPart) : { $schema: "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.0.0/schema.json" };
  meta.pageOrder = pages.map((p) => p.name);
  if (!pages.some((p) => p.name === meta.activePageName)) meta.activePageName = pages[0]?.name;
  parts.push(textPart("definition/pages/pages.json", stringify(meta)));
  // report.json: its report filters from the rows.
  const reportPart = rows.parts.find((p) => p.path === "definition/report.json");
  if (reportPart) {
    const report = parse(reportPart);
    const filters: Json[] = [];
    for (const f of rows.filters.filter((x) => !(x.page_id ?? x.page_name) && !(x.visual_id ?? x.visual_name)))
      try {
        filters.push(filterOf(f, r));
      } catch (e) {
        errors.push(`report ${(e as Error).message}`);
      }
    if (filters.length) report.filterConfig = { ...(report.filterConfig ?? {}), filters };
    else if (report.filterConfig?.filters?.length) {
      delete report.filterConfig.filters;
      if (!Object.keys(report.filterConfig).length) delete report.filterConfig;
    }
    parts.push(textPart("definition/report.json", stringify(report)));
  }
  // Report measures.
  if (rows.measures.length) {
    const entities: { name: string; measures: Json[] }[] = [];
    for (const m of rows.measures) {
      let e = entities.find((x) => x.name === m.table_name);
      if (!e) entities.push((e = { name: m.table_name, measures: [] }));
      e.measures.push({ name: m.name, dataType: m.data_type === "text" ? "Text" : "Double", expression: m.expression, ...(m.format ? { formatString: m.format } : {}), ...(m.description ? { description: m.description } : {}) });
    }
    parts.push(textPart("definition/reportExtensions.json", stringify({ $schema: "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/reportExtension/1.0.0/schema.json", name: "extension", entities })));
  }
  // Bookmarks and their order / groups.
  if (rows.bookmarks.length) {
    const items: Json[] = [];
    for (const b of sortedBy(rows.bookmarks)) {
      const raw = b.raw ? (JSON.parse(b.raw) as Json) : {};
      const { _groups, ...base } = raw;
      const name = b.name ?? newName();
      const json: Json = { $schema: base.$schema ?? "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/bookmark/1.2.0/schema.json", ...base, displayName: b.display_name, name };
      const state: Json = (json.explorationState ??= { version: "1.3", sections: {} });
      if (b.page_name) state.activeSection = b.page_name;
      if (b.page_name) {
        const section: Json = ((state.sections ??= {})[b.page_name] ??= {});
        const containers: Json = (section.visualContainers ??= {});
        const hidden = (b.hidden_visuals ?? "").split(/[\s,]+/).filter(Boolean);
        const page = pages.find((p) => p.name === b.page_name);
        const names = page ? visualsOf(page).map((v) => v.name).filter(Boolean) as string[] : Object.keys(containers);
        for (const n of new Set([...names, ...hidden, ...Object.keys(containers)])) {
          const c: Json = (containers[n] ??= {});
          const key = rows.visuals.find((v) => v.name === n)?.type === "group" ? "singleVisualGroup" : "singleVisual";
          const sv: Json = (c[key] ??= {});
          if (hidden.includes(n)) sv.display = { mode: "hidden" };
          else delete sv.display;
          if (!Object.keys(sv).length && Object.keys(c).length === 1) delete containers[n];
        }
      }
      const options: Json = { ...(json.options ?? {}) };
      const targets = (b.visuals ?? "").split(/[\s,]+/).filter(Boolean);
      if (targets.length) options.targetVisualNames = targets;
      else delete options.targetVisualNames;
      for (const [k, on] of [["suppressData", !b.apply_data], ["suppressDisplay", !b.apply_display], ["suppressActiveSection", !b.apply_page]] as const) on ? (options[k] = true) : delete options[k];
      if (Object.keys(options).length) json.options = options;
      else delete json.options;
      parts.push(textPart(`definition/bookmarks/${name}.bookmark.json`, stringify(json)));
      if (b.group_name) {
        let g = items.find((i) => i.children && (i.displayName ?? i.name) === b.group_name);
        if (!g) items.push((g = { ...((_groups as Json[] | undefined)?.find((x) => (x.displayName ?? x.name) === b.group_name) ?? { name: newName() }), displayName: b.group_name, children: [] }));
        g.children.push(name);
      } else items.push({ name });
    }
    const bm = rows.parts.find((p) => p.path === "definition/bookmarks/bookmarks.json");
    parts.push(textPart("definition/bookmarks/bookmarks.json", stringify({ ...(bm ? parse(bm) : { $schema: "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/bookmarksMetadata/1.0.0/schema.json" }), items })));
  }
  return { parts, errors };
}
