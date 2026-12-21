/**
 * Data Scientist: an analysis is rows of the database — its sources (semantic models of the library, files imported as
 * tables) and its tables (columns grouped or computed, filters, sort, top, totals, conditional formats). Each table is
 * computed by DAX on its model (or SQL on an imported file) and shown here as Power BI draws a table, one tab each. The
 * Excel workbook downloaded holds the same tables as CUBE formulas connected to the Power BI models (computed by Excel).
 */
import { useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { CodeIcon, DatabaseIcon, DownloadIcon, FlaskConicalIcon, Loader2Icon, PlusIcon, SheetIcon, TableIcon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker, useElement } from "@/components/pickers";
import { DataGrid } from "@/components/data-grid";
import { DaxConsole } from "@/features/views/dax-console";
import { TableView, type TableRow } from "@/features/analysis/table-view";
import { Empty } from "@/components/common";
import { Button } from "@/components/ui/button";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { errorText, post } from "@/lib/api";
import { db, dbChanged, useRows, type DatasetRow } from "@/lib/db";
import { keepFile } from "@/lib/store";

export const Route = createFileRoute("/scientist")({ component: Scientist, validateSearch: screenSearch });

type AnalysisRow = { id: number; title: string; description: string | null };
type SourceRow = { id: number; type: "semantic_model" | "raw_data"; name: string; dataset_id: number | null };
const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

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
