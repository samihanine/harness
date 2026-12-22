/**
 * An analysis (.mdx) drawn: its markdown and components, every query computed again when the page opens (Refresh: from
 * the source, not from the cache). The page's text is data: only the known components are drawn, no code of it runs.
 */
import { Component as ReactComponent, createContext, useCallback, useContext, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { AlertTriangleIcon, ArrowDownIcon, ArrowUpIcon, CheckCircle2Icon, CodeIcon, InfoIcon, LightbulbIcon, Loader2Icon, OctagonAlertIcon, RefreshCwIcon, TableIcon } from "lucide-react";
import { checkMdx, splitList, type Conditional, type MdxNode, type Props, type QueryData, type QuerySpec } from "@shared/mdx";
import { baseName } from "@shared/files";
import { ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { ExportButton, FileBar, Views, type ViewerProps } from "@/features/files/common";
import { MarkdownText } from "@/features/files/basic";
import { TextEditor, useText } from "@/features/files/text";
import { errorText, post } from "@/lib/api";
import { at } from "@/lib/projects";
import { cn } from "@/lib/utils";
import { ChartView, columnIndex } from "./chart";
import { cellStyle, formatValue } from "./format";
import { PowerBiFrame } from "./powerbi-frame";

type Result = { data?: QueryData; error?: string; busy: boolean };
type Page = { project: number; path: string; results: Record<string, Result> };
const PageContext = createContext<Page>({ project: 0, path: "", results: {} });
type Component = Extract<MdxNode, { type: "component" }>;

const truthy = (v: unknown) => v === true || v === "true";
/** `{"Revenue": "#,##0"}`, or one format for every figure. */
const formatOf = (formats: unknown, column: string): string | undefined => {
  if (typeof formats === "string") return formats;
  if (!formats || typeof formats !== "object") return undefined;
  const key = Object.keys(formats).find((k) => k.toLowerCase() === column.toLowerCase());
  return key ? String((formats as Record<string, unknown>)[key]) : undefined;
};

/** The queries of the page computed (each once; the unchanged ones kept while the page is edited). */
function useQueries(project: number, queries: QuerySpec[], active: boolean) {
  const [results, setResults] = useState<Record<string, Result>>({});
  const done = useRef(new Map<string, string>());
  const load = useCallback(
    (list: QuerySpec[], fresh = false) => {
      for (const q of list) {
        const key = JSON.stringify(q);
        done.current.set(q.name, key);
        setResults((r) => ({ ...r, [q.name]: { ...r[q.name], busy: true } }));
        const settle = (r: Partial<Result>) => done.current.get(q.name) === key && setResults((all) => ({ ...all, [q.name]: { ...r, busy: false } }));
        post<QueryData>(at(project, "query"), { query: q, fresh }).then((data) => settle({ data }), (e) => settle({ error: errorText(e) }));
      }
    },
    [project],
  );
  const wanted = JSON.stringify(queries);
  useEffect(() => load(queries.filter((q) => done.current.get(q.name) !== JSON.stringify(q))), [wanted, load]); // eslint-disable-line react-hooks/exhaustive-deps
  // Shown again: the queries on files asked again (the server computes them anew only if a file changed).
  const seen = useRef(false);
  useEffect(() => {
    if (active && seen.current) load(queries.filter((q) => q.files.length));
    seen.current = true;
  }, [active]); // eslint-disable-line react-hooks/exhaustive-deps
  return { results, refresh: () => load(queries, true), busy: Object.values(results).some((r) => r.busy) };
}

function Titled({ title, data, children }: { title?: unknown; data?: QueryData; children: (o: { table: boolean }) => ReactNode }) {
  const [query, setQuery] = useState(false);
  const [table, setTable] = useState(false);
  return (
    <figure className="group/fig flex min-w-0 flex-col rounded-2xl border bg-card p-4">
      <div className="flex min-h-7 items-center gap-1">
        <figcaption className="min-w-0 flex-1 text-[14px] font-semibold">{title ? String(title) : null}</figcaption>
        <div className="flex opacity-0 transition-opacity group-hover/fig:opacity-100 focus-within:opacity-100">
          <Button variant="ghost" size="icon-sm" title="The figures as a table" aria-label="The figures as a table" onClick={() => setTable(!table)}><TableIcon /></Button>
          <Button variant="ghost" size="icon-sm" title="The query" aria-label="The query" onClick={() => setQuery(!query)}><CodeIcon /></Button>
        </div>
      </div>
      {query && data && <pre className="mb-2 max-h-56 overflow-auto rounded-xl bg-muted/60 p-3 font-mono text-[11.5px] whitespace-pre-wrap">{data.source} · {data.rows.length.toLocaleString()} rows · {data.ms} ms{"\n\n"}{data.query}</pre>}
      {children({ table })}
    </figure>
  );
}

/** Waits for the component's query; `draw` may throw (a column that does not exist): said in its place. */
function WithData({ node, draw, small }: { node: Component; draw: (d: QueryData) => ReactNode; small?: boolean }) {
  const { results } = useContext(PageContext);
  const r = results[String(node.props.query)];
  if (!r || (r.busy && !r.data)) return <div className={cn("flex items-center justify-center gap-2 rounded-2xl border text-[12.5px] text-muted-foreground", small ? "h-24" : "h-48")}><Loader2Icon className="size-4 animate-spin" /> Computing…</div>;
  if (r.error) return <ErrorBox><b>{String(node.props.query)}</b>: {r.error}</ErrorBox>;
  let body: ReactNode;
  try {
    body = draw(r.data!);
  } catch (e) {
    body = <ErrorBox>{`<${node.name}> line ${node.line}: ${errorText(e)}`}</ErrorBox>;
  }
  return <div className={cn("min-w-0", r.busy && "opacity-60 transition-opacity")}>{body}</div>;
}
const need = (d: QueryData, name: unknown) => {
  const i = columnIndex(d, name);
  if (i < 0) throw new Error(`no column "${name}" in "${d.name}" (${d.columns.map((c) => c.name).join(", ")})`);
  return i;
};

function Kpi({ d, p }: { d: QueryData; p: Props }) {
  const row = d.rows[Math.max(0, (Number(p.row) || 1) - 1)];
  const v = row?.[need(d, p.value)];
  let delta: number | undefined;
  if (p.delta !== undefined) delta = Number(row?.[need(d, p.delta)]);
  else if (p.compare !== undefined) {
    const before = Number(row?.[need(d, p.compare)]);
    if (before && typeof v === "number") delta = (v - before) / Math.abs(before);
  }
  const known = delta !== undefined && Number.isFinite(delta);
  const good = known && (delta! >= 0) === (String(p.good ?? "up") !== "down");
  return (
    <div className="@container flex h-full min-w-0 flex-col gap-1 rounded-2xl border bg-card px-5 py-4">
      <div className="text-[12.5px] text-muted-foreground">{String(p.label ?? p.value)}</div>
      <div className="text-[clamp(17px,15cqw,28px)] leading-tight font-semibold tracking-tight">{v === null || v === undefined ? "—" : formatValue(v, p.format as string | undefined)}</div>
      {known && (
        <div className={cn("flex items-center gap-1 text-[12.5px] font-medium", good ? "text-success" : "text-destructive")}>
          {delta! >= 0 ? <ArrowUpIcon className="size-3.5" /> : <ArrowDownIcon className="size-3.5" />}
          {`${delta! >= 0 ? "+" : ""}${(delta! * 100).toLocaleString(undefined, { maximumFractionDigits: 1 })}%`}
          {p.compare !== undefined && <span className="font-normal text-muted-foreground">vs {String(p.compare)}</span>}
        </div>
      )}
      {p.note !== undefined && <div className="text-[12px] text-muted-foreground">{String(p.note)}</div>}
    </div>
  );
}

const th = "border-b-2 border-foreground/60 px-3 py-1.5 font-semibold whitespace-nowrap";
const td = "border-b border-border/60 px-3 py-1 whitespace-nowrap";

export function DataTable({ d, p = {} }: { d: QueryData; p?: Props }) {
  const [all, setAll] = useState(false);
  const limit = Number(p.rows) || 200;
  const shown = p.columns ? splitList(p.columns).map((c) => need(d, c)) : d.columns.map((_, i) => i);
  const rows = all ? d.rows : d.rows.slice(0, limit);
  const formats = (Array.isArray(p.conditional) ? p.conditional : []) as Conditional[];
  const number = shown.map((i) => d.rows.some((r) => typeof r[i] === "number"));
  const range = (i: number) => {
    const n = d.rows.map((r) => r[i]).filter((x): x is number => typeof x === "number");
    return n.length ? { min: Math.min(...n), max: Math.max(...n) } : undefined;
  };
  const ranges = formats.length ? shown.map(range) : [];
  return (
    <div className="max-h-[560px] min-h-0 overflow-auto">
      <table className="w-full border-separate border-spacing-0 text-[12.5px]">
        <thead className="sticky top-0 z-10 bg-card"><tr>{shown.map((i, k) => <th key={i} className={cn(th, number[k] ? "text-right" : "text-left")}>{d.columns[i].name}</th>)}</tr></thead>
        <tbody>
          {rows.map((r, n) => (
            <tr key={n} className="hover:bg-muted/40">
              {shown.map((i, k) => <td key={i} className={cn(td, typeof r[i] === "number" && "text-right tabular-nums")} style={cellStyle(r[i], d.columns[i].name, formats, ranges[k])}>{formatValue(r[i], formatOf(p.formats, d.columns[i].name))}</td>)}
            </tr>
          ))}
        </tbody>
        {d.total && <tfoot className="sticky bottom-0 bg-card"><tr>{shown.map((i, k) => <td key={i} className={cn("border-t-2 border-foreground/60 px-3 py-1.5 font-semibold whitespace-nowrap", number[k] && "text-right tabular-nums")}>{d.total![i] === null || d.total![i] === undefined ? (k === 0 ? "Total" : "") : formatValue(d.total![i], formatOf(p.formats, d.columns[i].name))}</td>)}</tr></tfoot>}
      </table>
      {!d.rows.length && <div className="py-4 text-center text-[13px] text-muted-foreground">No rows.</div>}
      {rows.length < d.rows.length && <button onClick={() => setAll(true)} className="w-full py-2 text-[12.5px] text-muted-foreground hover:text-foreground">Show all {d.rows.length.toLocaleString()} rows</button>}
      {d.truncated ? <div className="py-1.5 text-[12px] text-muted-foreground">Limited to {d.rows.length.toLocaleString()} rows{d.truncated > d.rows.length ? ` of ${d.truncated.toLocaleString()}` : ""}.</div> : null}
    </div>
  );
}

/** One column's values as headers, the figures at the crossings (summed when several rows meet there). */
function Pivot({ d, p }: { d: QueryData; p: Props }) {
  const left = splitList(p.rows).map((c) => need(d, c));
  const across = need(d, p.columns);
  const values = splitList(p.values).map((c) => need(d, c));
  const text = (v: unknown) => (v === null || v === undefined || v === "" ? "(blank)" : formatValue(v));
  const headers: string[] = [];
  const lines = new Map<string, { labels: string[]; cells: Map<string, number> }>();
  for (const r of d.rows) {
    const h = text(r[across]);
    if (!headers.includes(h)) headers.push(h);
    const labels = left.map((i) => text(r[i]));
    const k = labels.join("\u0001");
    const line = lines.get(k) ?? { labels, cells: new Map<string, number>() };
    lines.set(k, line);
    values.forEach((i, n) => {
      if (r[i] !== null && r[i] !== undefined) line.cells.set(`${h}\u0001${n}`, (line.cells.get(`${h}\u0001${n}`) ?? 0) + Number(r[i]));
    });
  }
  const totals = truthy(p.totals);
  const cols = headers.slice(0, 60).flatMap((h) => values.map((i, n) => ({ key: `${h}\u0001${n}`, n, label: values.length > 1 ? `${h} · ${d.columns[i].name}` : h })));
  const all = [...lines.values()];
  const show = (v: number | undefined, n: number) => (v === undefined ? "" : formatValue(v, formatOf(p.formats, d.columns[values[n]].name)));
  const sum = (l: { cells: Map<string, number> }, n: number) => headers.reduce((a, h) => a + (l.cells.get(`${h}\u0001${n}`) ?? 0), 0);
  return (
    <div className="max-h-[560px] overflow-auto">
      <table className="w-full border-separate border-spacing-0 text-[12.5px]">
        <thead className="sticky top-0 z-10 bg-card"><tr>{left.map((i) => <th key={i} className={cn(th, "text-left")}>{d.columns[i].name}</th>)}{cols.map((c) => <th key={c.key} className={cn(th, "text-right")}>{c.label}</th>)}{totals && values.map((i) => <th key={i} className={cn(th, "text-right")}>Total{values.length > 1 ? ` · ${d.columns[i].name}` : ""}</th>)}</tr></thead>
        <tbody>{all.slice(0, 1000).map((l, k) => <tr key={k} className="hover:bg-muted/40">{l.labels.map((x, i) => <td key={i} className={td}>{x}</td>)}{cols.map((c) => <td key={c.key} className={cn(td, "text-right tabular-nums")}>{show(l.cells.get(c.key), c.n)}</td>)}{totals && values.map((i, n) => <td key={i} className={cn(td, "text-right font-semibold tabular-nums")}>{show(sum(l, n), n)}</td>)}</tr>)}</tbody>
        {totals && <tfoot className="sticky bottom-0 bg-card"><tr>{left.map((i, k) => <td key={i} className="border-t-2 border-foreground/60 px-3 py-1.5 font-semibold">{k ? "" : "Total"}</td>)}{cols.map((c) => <td key={c.key} className="border-t-2 border-foreground/60 px-3 py-1.5 text-right font-semibold tabular-nums">{show(all.reduce((a, l) => a + (l.cells.get(c.key) ?? 0), 0), c.n)}</td>)}{values.map((i, n) => <td key={i} className="border-t-2 border-foreground/60 px-3 py-1.5 text-right font-semibold tabular-nums">{show(all.reduce((a, l) => a + sum(l, n), 0), n)}</td>)}</tr></tfoot>}
      </table>
    </div>
  );
}

const CALLOUTS: Record<string, { icon: ReactNode; box: string }> = {
  info: { icon: <InfoIcon className="text-[#257de0]" />, box: "border-[#257de0]/30 bg-[#257de0]/5" },
  insight: { icon: <LightbulbIcon className="text-primary" />, box: "border-primary/40 bg-primary/5" },
  success: { icon: <CheckCircle2Icon className="text-success" />, box: "border-success/30 bg-success/5" },
  warning: { icon: <AlertTriangleIcon className="text-warning" />, box: "border-warning/30 bg-warning/5" },
  danger: { icon: <OctagonAlertIcon className="text-destructive" />, box: "border-destructive/30 bg-destructive/5" },
};

function TabsView({ node }: { node: Component }) {
  const tabs = node.children.filter((c): c is Component => c.type === "component" && c.name === "Tab");
  const [open, setOpen] = useState(0);
  const i = Math.min(open, tabs.length - 1);
  return (
    <div className="flex min-w-0 flex-col gap-4">
      <div className="flex gap-1 overflow-x-auto border-b" role="tablist">{tabs.map((t, k) => <button key={k} role="tab" aria-selected={k === i} onClick={() => setOpen(k)} className={cn("-mb-px border-b-2 px-3 py-2 text-[13.5px] whitespace-nowrap", k === i ? "border-foreground font-medium" : "border-transparent text-muted-foreground hover:text-foreground")}>{String(t.props.title ?? `Tab ${k + 1}`)}</button>)}</div>
      {tabs[i] && <Nodes nodes={tabs[i].children} key={i} />}
    </div>
  );
}

function Node({ node }: { node: MdxNode }) {
  const { project, path } = useContext(PageContext);
  if (node.type === "markdown") return <MarkdownText text={node.text} project={project} path={path} />;
  const p = node.props;
  switch (node.name) {
    case "KPI": return <WithData node={node} small draw={(d) => <Kpi d={d} p={p} />} />;
    case "Table": return <WithData node={node} draw={(d) => <Titled title={p.title} data={d}>{() => <DataTable d={d} p={p} />}</Titled>} />;
    case "Pivot": return <WithData node={node} draw={(d) => <Titled title={p.title} data={d}>{({ table }) => (table ? <DataTable d={d} p={{ formats: p.formats }} /> : <Pivot d={d} p={p} />)}</Titled>} />;
    case "Chart": return <WithData node={node} draw={(d) => <Titled title={p.title} data={d}>{({ table }) => (table ? <DataTable d={d} p={{ formats: p.format }} /> : <Guard key={JSON.stringify(p)}><ChartView data={d} props={p} /></Guard>)}</Titled>} />;
    case "PowerBI": return <div className="flex min-w-0 flex-col gap-2">{p.title !== undefined && <div className="text-[14px] font-semibold">{String(p.title)}</div>}<PowerBiFrame key={`${p.report}:${p.page}:${p.visual}`} props={p} /></div>;
    // Side by side while they are wide enough, then under each other.
    case "Row": {
      const kids = node.children.filter((c) => c.type === "component" || c.text.trim());
      const small = kids.every((c) => c.type === "component" && c.name === "KPI");
      return <div className="grid items-stretch gap-4" style={{ gridTemplateColumns: `repeat(auto-fit, minmax(min(100%, ${small ? 140 : 320}px), 1fr))` }}>{kids.map((c, i) => <Node key={i} node={c} />)}</div>;
    }
    case "Tabs": return <TabsView node={node} />;
    case "Tab": return <Nodes nodes={node.children} />;
    case "Callout": {
      const c = CALLOUTS[String(p.type ?? "info")] ?? CALLOUTS.info;
      return <div className={cn("flex gap-3 rounded-2xl border px-4 py-3 [&>svg]:mt-0.5 [&>svg]:size-4.5 [&>svg]:shrink-0", c.box)}>{c.icon}<div className="min-w-0 flex-1">{p.title !== undefined && <div className="mb-1 font-semibold">{String(p.title)}</div>}<Nodes nodes={node.children} /></div></div>;
    }
    default: return null;
  }
}
const Nodes = ({ nodes }: { nodes: MdxNode[] }) => <div className="flex min-w-0 flex-col gap-4">{nodes.map((n, i) => (n.type === "component" && n.name === "Query" ? null : <Node key={i} node={n} />))}</div>;

/** A chart that cannot be drawn says why, in its place. */
class Guard extends ReactComponent<{ children: ReactNode }, { error?: string }> {
  state: { error?: string } = {};
  static getDerivedStateFromError = (e: unknown) => ({ error: errorText(e) });
  render = () => (this.state.error ? <ErrorBox>{this.state.error}</ErrorBox> : this.props.children);
}

export function AnalysisViewer({ project, path, version, active }: ViewerProps) {
  const file = useText(project, path, version);
  const [view, setView] = useState<"page" | "edit">("page");
  const checked = useMemo(() => (file.text === undefined ? undefined : checkMdx(file.text)), [file.text]);
  // While the text is being edited, the queries wait for the page to be shown again.
  const [queries, setQueries] = useState<QuerySpec[]>([]);
  useEffect(() => void (view === "page" && checked && setQueries(checked.queries)), [view, checked]);
  const { results, refresh, busy } = useQueries(project, queries, active);
  const page = useMemo(() => ({ project, path, results }), [project, path, results]);
  return (
    <>
      <FileBar project={project} path={path} views={<Views value={view} onChange={setView} options={[{ id: "page", label: "Page" }, { id: "edit", label: "Edit" }]} />}>
        <Button variant="ghost" size="sm" disabled={busy || !queries.length} onClick={refresh}>{busy ? <Loader2Icon className="animate-spin" /> : <RefreshCwIcon />} Refresh</Button>
        {queries.length > 0 && <ExportButton project={project} path={path} format="xlsx" label="Excel" name={baseName(path)} />}
      </FileBar>
      {view === "edit" || file.error ? <TextEditor file={file} path={path} /> : !checked ? <Loading /> : (
        <div className="min-h-0 flex-1 overflow-auto">
          <div className="mx-auto max-w-5xl px-8 py-7 text-[14.5px]">
            {checked.errors.length > 0 && <ErrorBox className="mb-5"><div className="flex flex-col gap-0.5">{checked.errors.slice(0, 8).map((e, i) => <div key={i}>{e}</div>)}</div></ErrorBox>}
            <PageContext.Provider value={page}><Nodes nodes={checked.nodes} /></PageContext.Provider>
            {!checked.nodes.length && !checked.errors.length && <span className="text-muted-foreground">Empty analysis: ask the assistant, or write it in Edit.</span>}
          </div>
        </div>
      )}
    </>
  );
}
