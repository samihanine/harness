/**
 * Data Scientist: an analysis is rows of the database — its sources (semantic models of the library, files imported as
 * tables) and its tables (columns grouped or computed, filters, sort, top, totals, conditional formats). Each table is
 * computed by DAX on its model (or SQL on an imported file) and shown here as Power BI draws a table, one tab each. The
 * Excel workbook downloaded holds the same tables as CUBE formulas connected to the Power BI models (computed by Excel).
 */
import { useEffect, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { CodeIcon, DatabaseIcon, DownloadIcon, FlaskConicalIcon, Loader2Icon, PlusIcon, RefreshCwIcon, SheetIcon, TableIcon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker, useElement } from "@/components/pickers";
import { DataGrid } from "@/components/data-grid";
import { DaxConsole } from "@/features/views/dax-console";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { errorText, get, post } from "@/lib/api";
import { db, dbChanged, useRows, type DatasetRow } from "@/lib/db";
import { keepFile } from "@/lib/store";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/scientist")({ component: Scientist, validateSearch: screenSearch });

type AnalysisRow = { id: number; title: string; description: string | null };
type TableRow = { id: number; analysis_id: number; name: string; position: number; description: string | null };
type SourceRow = { id: number; type: "semantic_model" | "raw_data"; name: string; dataset_id: number | null };
type Format = { column_name: string; rule: string; value1: string | null; value2: string | null; fill: string | null; font_color: string | null; bold: number | null };
type Data = { table: TableRow; columns: { name: string; kind: string; format: string | null; width: number | null }[]; rows: unknown[][]; total?: unknown[]; formats: Format[]; query: string; truncated?: number; ms: number };

const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

/** A value as its Excel-style format shows it (#,##0 / 0.0% / 0.00 € / dd/mm/yyyy…). */
function formatValue(v: unknown, format: string | null) {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}/.test(v)) {
    const d = new Date(v);
    return Number.isNaN(d.getTime()) ? v : /h|m:s/i.test(format ?? "") ? d.toLocaleString() : d.toLocaleDateString();
  }
  const n = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" && !Number.isNaN(Number(v)) ? Number(v) : undefined;
  if (n === undefined) return String(v);
  const code = (format ?? "").split(";")[0];
  const number = code.match(/[#0,.]+/)?.[0];
  if (!number) return Number.isInteger(n) ? n.toLocaleString() : n.toLocaleString(undefined, { maximumFractionDigits: 2 });
  const decimals = number.split(".")[1]?.replace(/[^0]/g, "").length ?? 0;
  const percent = code.includes("%");
  const text = (percent ? n * 100 : n).toLocaleString(undefined, { minimumFractionDigits: decimals, maximumFractionDigits: decimals, useGrouping: number.includes(",") });
  const [before, after] = code.split(number);
  return `${before.replace(/["\\]/g, "")}${text}${(after ?? "").replace(/["\\]/g, "")}`;
}

/** The style of a cell from the table's conditional formats (scales and bars against the column's values). */
function cellStyle(v: unknown, column: string, formats: Format[], range: { min: number; max: number } | undefined): React.CSSProperties {
  const n = typeof v === "number" ? v : Number(v);
  const style: React.CSSProperties = {};
  for (const f of formats.filter((x) => x.column_name === column)) {
    const a = Number(f.value1);
    const b = Number(f.value2);
    const hit =
      f.rule === "greater" ? n > a :
      f.rule === "less" ? n < a :
      f.rule === "between" ? n >= a && n <= b :
      f.rule === "equal" ? String(v) === f.value1 || n === a :
      f.rule === "text" ? String(v ?? "").toLowerCase().includes((f.value1 ?? "").toLowerCase()) : false;
    if (hit) Object.assign(style, f.fill && { background: f.fill }, f.font_color && { color: f.font_color }, f.bold && { fontWeight: 600 });
    if ((f.rule === "color_scale" || f.rule === "data_bar") && range && Number.isFinite(n)) {
      const t = range.max === range.min ? 1 : (n - range.min) / (range.max - range.min);
      if (f.rule === "color_scale") style.background = `color-mix(in srgb, ${f.fill ?? "#63be7b"} ${Math.round(t * 85)}%, transparent)`;
      else style.backgroundImage = `linear-gradient(90deg, ${f.fill ?? "#638ec6"}55 ${Math.round(t * 100)}%, transparent ${Math.round(t * 100)}%)`;
    }
  }
  return style;
}

/** One table of the analysis, computed and drawn like a Power BI table (header, rows, total, conditional formats). */
function TableView({ table, version }: { table: TableRow; version: unknown }) {
  const [data, setData] = useState<Data>();
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);
  const [showQuery, setShowQuery] = useState(false);
  const load = (fresh = false) => {
    setBusy(true);
    get<Data>(`/analysis-tables/${table.id}/data${fresh ? "?fresh=1" : ""}`).then((d) => (setData(d), setError(undefined)), (e) => setError(errorText(e))).finally(() => setBusy(false));
  };
  useEffect(() => load(), [table.id, version]); // eslint-disable-line react-hooks/exhaustive-deps
  const ranges = data?.columns.map((_, i) => {
    const nums = data.rows.map((r) => Number(r[i])).filter(Number.isFinite);
    return nums.length ? { min: Math.min(...nums), max: Math.max(...nums) } : undefined;
  });
  const numeric = (i: number) => data!.rows.some((r) => typeof r[i] === "number");
  return (
    <div className="flex min-h-0 flex-1 flex-col gap-2 p-5">
      <div className="flex flex-wrap items-center gap-2">
        <div className="min-w-0 flex-1">
          <div className="text-[15px] font-semibold">{table.name}</div>
          {table.description && <div className="text-[12.5px] text-muted-foreground">{table.description}</div>}
        </div>
        <span className="text-[12px] text-muted-foreground tabular-nums">{data ? `${data.rows.length.toLocaleString()} rows${data.truncated ? ` (of ${data.truncated.toLocaleString()})` : ""} · ${data.ms} ms` : ""}</span>
        <Button variant="ghost" size="sm" onClick={() => setShowQuery(!showQuery)}><CodeIcon /> Query</Button>
        <Button variant="ghost" size="sm" onClick={() => load(true)} disabled={busy}>{busy ? <Loader2Icon className="animate-spin" /> : <RefreshCwIcon />} Refresh</Button>
      </div>
      {showQuery && data && <pre className="max-h-48 overflow-auto rounded-2xl border bg-muted/30 p-3 font-mono text-[11.5px]">{data.query}</pre>}
      {error && <ErrorBox>{error}</ErrorBox>}
      {data ? (
        <div className={cn("min-h-0 self-start overflow-auto rounded-xl border bg-card", busy && "opacity-70")}>
          <table className="border-collapse text-[12.5px]">
            <thead className="sticky top-0 bg-card">
              <tr>
                {data.columns.map((c, i) => (
                  <th key={c.name} style={c.width ? { minWidth: c.width } : undefined} className={cn("border-b-2 border-foreground/70 px-3 py-1.5 text-left font-semibold whitespace-nowrap", numeric(i) && "text-right")}>{c.name}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {data.rows.map((r, n) => (
                <tr key={n} className="hover:bg-muted/40">
                  {data.columns.map((c, i) => (
                    <td key={c.name} style={cellStyle(r[i], c.name, data.formats, ranges?.[i])} className={cn("border-b border-border/60 px-3 py-1 whitespace-nowrap", typeof r[i] === "number" && "text-right tabular-nums")}>{formatValue(r[i], c.format)}</td>
                  ))}
                </tr>
              ))}
            </tbody>
            {data.total && (
              <tfoot className="sticky bottom-0 bg-card">
                <tr>
                  {data.columns.map((c, i) => (
                    <td key={c.name} className={cn("border-t-2 border-foreground/70 px-3 py-1.5 font-semibold whitespace-nowrap", typeof data.total![i] === "number" && "text-right tabular-nums")}>{formatValue(data.total![i], c.format)}</td>
                  ))}
                </tr>
              </tfoot>
            )}
          </table>
          {!data.rows.length && <div className="p-4 text-[13px] text-muted-foreground">No rows.</div>}
        </div>
      ) : (
        !error && <div className="flex flex-1 items-center justify-center gap-2 text-[13px] text-muted-foreground"><Loader2Icon className="size-4 animate-spin" /> Computing…</div>
      )}
    </div>
  );
}

/** The sources: the library's models it uses and the files imported as tables (a file chosen here is imported). */
function Sources({ analysis }: { analysis: AnalysisRow }) {
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  const { rows: datasets } = useRows<DatasetRow>("dataset", undefined, { limit: 1000 });
  const [model, setModel] = useState("");
  const importFiles = async (files: FileList) => {
    setBusy(true);
    try {
      for (const f of Array.from(files)) {
        const ref = await keepFile(f, f.name);
        await post(`/analyses/${analysis.id}/import`, { fileId: ref.id });
        toast.success(`${f.name} imported as a table`);
      }
      dbChanged();
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="flex min-h-0 flex-1 flex-col gap-3 p-5">
      <div className="flex flex-wrap items-center gap-2">
        <div className="flex-1 text-[12.5px] text-muted-foreground">What the tables are computed from: semantic models of the library (DAX), or Excel / CSV files imported as tables (SQL).</div>
        <select value={model} onChange={(e) => setModel(e.target.value)} className="input h-8 w-64 py-0 text-[12.5px]">
          <option value="">A semantic model…</option>
          {(datasets ?? []).map((d) => <option key={d.id} value={d.id}>{d.name}</option>)}
        </select>
        <Button variant="outline" size="sm" disabled={!model} onClick={() => tell(db.insert("source", { analysis_id: analysis.id, type: "semantic_model", dataset_id: Number(model), name: datasets?.find((d) => d.id === Number(model))?.name ?? "Model" }).then(() => setModel("")))}><PlusIcon /> Add</Button>
        <input ref={input} type="file" hidden multiple accept=".xlsx,.xlsm,.xls,.csv,.tsv" onChange={(e) => e.target.files?.length && void importFiles(e.target.files)} />
        <Button variant="outline" size="sm" disabled={busy} onClick={() => input.current?.click()}>{busy ? <Loader2Icon className="animate-spin" /> : <UploadIcon />} Import a file</Button>
      </div>
      <DataGrid table="source" where={{ analysis_id: analysis.id }} columns={["id", "type", "name", "dataset_id", "sheet", "raw_table", "row_count", "columns"]} canAdd={false} className="min-h-0 flex-1" empty="No source yet: add a model, import a file, or ask the assistant." />
    </div>
  );
}

function Scientist() {
  const { rows: analyses, current, select } = useElement<AnalysisRow>("scientist", "analysis");
  const { rows: tableRows, data: version } = useRows<TableRow>(current ? "analysis_table" : undefined, { analysis_id: current?.id }, { limit: 200 });
  const tables = [...(tableRows ?? [])].sort((a, b) => a.position - b.position || a.id - b.id);
  const { rows: sources } = useRows<SourceRow>(current ? "source" : undefined, { analysis_id: current?.id });
  const { rows: datasets } = useRows<DatasetRow>("dataset", undefined, { limit: 1000 });
  const [tab, setTab] = useState<string>("");
  const shownTab = tab === "sources" || tab === "dax" || tables.some((t) => `t${t.id}` === tab) ? tab : tables[0] ? `t${tables[0].id}` : "sources";
  const models = (sources ?? []).filter((s) => s.type === "semantic_model" && s.dataset_id).map((s) => ({ id: s.dataset_id!, name: datasets?.find((d) => d.id === s.dataset_id)?.name ?? s.name }));
  const create = () => tell(db.insert("analysis", { title: "New analysis" }).then((r) => r.id && select(r.id)));
  const chat = useChat({
    screen: "scientist",
    item: current ? { kind: "analysis", id: current.id } : undefined,
    onEffect: (name, data) => {
      const it = data as { kind?: string; id?: number };
      if (name === "item" && it?.kind === "analysis" && it.id) select(it.id);
    },
  });
  const table = tables.find((t) => `t${t.id}` === shownTab);
  return (
    <Workspace
      screen="scientist"
      title="Data Scientist"
      item={<RowPicker rows={analyses} current={current} onSelect={select} onCreate={create} createLabel="New analysis" onRename={(a, title) => tell(db.update("analysis", a.id, { title }))} onDelete={(a) => tell(db.remove("analysis", a.id))} empty="No analysis" library="analysis" />}
      actions={current && <Button variant="dark" size="sm" asChild><a href={`/api/analyses/${current.id}/xlsx`} download><DownloadIcon /> Download Excel</a></Button>}
      tabs={current ? [...tables.map((t) => ({ id: `t${t.id}`, label: t.name, icon: <TableIcon /> })), { id: "sources", label: "Sources", icon: <DatabaseIcon />, count: sources?.length || undefined }, { id: "dax", label: "DAX", icon: <CodeIcon /> }] : undefined}
      tab={shownTab}
      onTab={setTab}
      scroll={false}
      chat={<ChatPanel chat={chat} screen="scientist" itemLabel={(x) => analyses.find((a) => String(a.id) === x)?.title} accept="image/*,.xlsx,.xlsm,.csv" placeholder={current ? "Ask for a table, a breakdown, a comparison…" : "Describe the analysis to make…"} suggestions={["Revenue by region and month, with the growth vs last year", "Top 10 customers with their share of the total", "Compare my file (attach it) with the model's figures"]} />}
    >
      {!current ? (
        <Empty icon={<FlaskConicalIcon />} title="No analysis yet">
          Ask the assistant (it creates one) or start empty: tables computed on the library's models or on your files, downloaded as an Excel workbook connected to Power BI.
          <div><Button variant="dark" size="sm" className="mt-3" onClick={create}><PlusIcon /> New analysis</Button></div>
        </Empty>
      ) : shownTab === "sources" ? (
        <Sources analysis={current} />
      ) : shownTab === "dax" ? (
        <div className="min-h-0 flex-1 overflow-auto"><DaxConsole models={models.length ? models : (datasets ?? []).map((d) => ({ id: d.id, name: d.name }))} /></div>
      ) : table ? (
        <TableView key={table.id} table={table} version={version} />
      ) : (
        <Empty icon={<SheetIcon />} title="No table yet">Ask the assistant for a table: it adds a source and the table's columns, filters and formats.</Empty>
      )}
    </Workspace>
  );
}
