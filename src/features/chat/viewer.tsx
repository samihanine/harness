/**
 * The general chat's viewer: tabs next to the conversation (opened by the user or the assistant), each drawing one
 * thing — a live Power BI report, a DAX query's result as a table or a pivot, a document's markdown, a workbook's
 * sheets, a presentation's slides, an analysis's tables, a file (picture, PDF, text, Office as markdown), a folder of
 * the user's computer to browse, one of its files, or a note.
 */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import { BarChart3Icon, ChevronRightIcon, CodeIcon, DownloadIcon, FileIcon, FileTextIcon, FlaskConicalIcon, FolderIcon, Loader2Icon, NotebookTextIcon, PresentationIcon, RefreshCwIcon, SheetIcon, TableIcon, XIcon } from "lucide-react";
import type { Pivot, TabKind, ViewTab } from "@shared/tabs";
import { IMAGE_FILE, TEXT_FILE } from "@shared/tabs";
import { parseSlides } from "@shared/slides";
import { Markdown } from "@/components/markdown";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { SheetGrid, type View } from "@/features/workbook/sheet-grid";
import { TableView, formatValue, type TableRow } from "@/features/analysis/table-view";
import { FullScreen, Preview } from "@/features/presenter/present";
import { useTemplates, type Layout } from "@/features/presenter/slides";
import { useEmbed } from "@/features/powerbi/embed";
import { computerBlob, listComputer, type ComputerEntry } from "@/features/folder/computer";
import { errorText, fileUrl, get, post, upload } from "@/lib/api";
import { embedRef, useRows, type ReportRow } from "@/lib/db";
import { cn } from "@/lib/utils";

export const TAB_ICONS: Record<TabKind, ReactNode> = {
  report: <BarChart3Icon />,
  table: <TableIcon />,
  document: <FileTextIcon />,
  workbook: <SheetIcon />,
  presentation: <PresentationIcon />,
  analysis: <FlaskConicalIcon />,
  file: <FileIcon />,
  folder: <FolderIcon />,
  folder_file: <FileIcon />,
  markdown: <NotebookTextIcon />,
};

export const newTabId = () => `t${Date.now().toString(36)}${Math.random().toString(36).slice(2, 5)}`;

/** The tabs as pills, each with its close button. */
export function TabBar({ tabs, active, onShow, onClose }: { tabs: ViewTab[]; active?: string; onShow: (id: string) => void; onClose: (id: string) => void }) {
  return (
    <div className="flex min-w-0 flex-1 gap-1 overflow-x-auto">
      {tabs.map((t) => (
        <div key={t.id} className={cn("group flex max-w-56 shrink-0 items-center gap-1.5 rounded-full border py-1 pr-1 pl-2.5 text-[12.5px] [&_svg]:size-3.5", t.id === active ? "border-foreground bg-foreground text-background" : "bg-card text-muted-foreground hover:bg-muted hover:text-foreground")}>
          <button onClick={() => onShow(t.id)} className="flex min-w-0 items-center gap-1.5" title={t.title}>
            {TAB_ICONS[t.kind]}
            <span className="truncate">{t.title}</span>
          </button>
          <button onClick={() => onClose(t.id)} aria-label={`Close ${t.title}`} className="rounded-full p-0.5 opacity-60 hover:opacity-100">
            <XIcon />
          </button>
        </div>
      ))}
    </div>
  );
}

const Loading = () => <div className="flex flex-1 items-center justify-center text-muted-foreground"><Loader2Icon className="size-5 animate-spin" /></div>;

/** What a tab shows. `onOpen`: another tab (a folder's file). */
export function TabContent({ tab, onOpen }: { tab: ViewTab; onOpen: (t: ViewTab) => void }) {
  switch (tab.kind) {
    case "report": return <ReportTab id={tab.ref!} page={tab.page} />;
    case "table": return <QueryTab dataset={tab.ref!} dax={tab.dax ?? ""} pivot={tab.pivot} />;
    case "document": return <TextTab url={`/api/library/resources/${tab.ref}/markdown?inline=1`} name="document.md" download={`/api/library/resources/${tab.ref}/markdown`} />;
    case "workbook": return <WorkbookTab id={tab.ref!} sheet={tab.sheet} />;
    case "presentation": return <PresentationTab id={tab.ref!} />;
    case "analysis": return <AnalysisTab id={tab.ref!} />;
    case "file": return tab.file ? <FileTab file={tab.file} /> : null;
    case "folder": return <FolderTab folder={tab.folder ?? ""} path={tab.path ?? ""} onOpen={onOpen} />;
    case "folder_file": return <ComputerFileTab folder={tab.folder ?? ""} path={tab.path ?? ""} />;
    case "markdown": return <div className="min-h-0 flex-1 overflow-auto p-6 text-[14px]"><Markdown>{tab.markdown ?? ""}</Markdown></div>;
  }
}

/* ------------------------------------------ Power BI ------------------------------------------ */

function ReportTab({ id, page }: { id: number; page?: string }) {
  const { rows } = useRows<ReportRow>("report", { id }, { limit: 1 });
  const r = rows?.[0];
  const ref = useMemo(() => embedRef(r), [r?.pbi_id]); // eslint-disable-line react-hooks/exhaustive-deps
  const embed = useEmbed(ref);
  // The page asked for (its Power BI name or display name), once the report is there.
  useEffect(() => {
    const report = embed.report;
    if (!report || !page) return;
    void report.getPages().then((pages) => pages.find((p) => p.name === page || p.displayName === page)?.setActive()).catch(() => undefined);
  }, [embed.report, page]);
  if (rows && !r) return <div className="p-5"><ErrorBox>No report {id} for you.</ErrorBox></div>;
  if (r && !r.pbi_id) return <div className="p-5"><ErrorBox>This report is not in Power BI yet.</ErrorBox></div>;
  return (
    <div className="relative min-h-0 flex-1">
      {embed.error && <div className="absolute inset-x-0 top-0 z-10 p-5"><ErrorBox>{embed.error}</ErrorBox></div>}
      {embed.loading && <div className="absolute inset-0 z-10 flex items-center justify-center text-muted-foreground"><Loader2Icon className="size-5 animate-spin" /></div>}
      <div ref={embed.element} className="h-full w-full [&_iframe]:border-0" />
    </div>
  );
}

const short = (key: string) => key.replace(/^.*\[(.+)\]$/, "$1");

/** A pivot of rows: the row columns' values as lines, the column's values as headers, the values summed. */
function pivotOf(data: Record<string, unknown>[], p: Pivot) {
  const keyOf = (r: Record<string, unknown>, cols: string[]) => cols.map((c) => String(r[c] ?? "")).join("\u0001");
  const headers = p.columns ? [...new Set(data.map((r) => String(r[p.columns!] ?? "")))].sort((a, b) => a.localeCompare(b, undefined, { numeric: true })) : [""];
  const lines = new Map<string, { labels: string[]; cells: Map<string, number> }>();
  const totals = new Map<string, number>();
  for (const r of data) {
    const k = keyOf(r, p.rows);
    const line = lines.get(k) ?? { labels: p.rows.map((c) => String(r[c] ?? "")), cells: new Map() };
    lines.set(k, line);
    const h = p.columns ? String(r[p.columns] ?? "") : "";
    for (const v of p.values) {
      const n = Number(r[v]) || 0;
      const cell = `${h}\u0001${v}`;
      line.cells.set(cell, (line.cells.get(cell) ?? 0) + n);
      totals.set(cell, (totals.get(cell) ?? 0) + n);
    }
  }
  const columns = headers.flatMap((h) => p.values.map((v) => ({ key: `${h}\u0001${v}`, label: p.columns ? (p.values.length > 1 ? `${h} · ${v}` : h) : v })));
  const sorted = [...lines.values()].sort((a, b) => a.labels.join(" ").localeCompare(b.labels.join(" "), undefined, { numeric: true }));
  return { columns, lines: sorted, totals };
}

/** A DAX query's result (the app's limits apply): a table, or a pivot. */
function QueryTab({ dataset, dax, pivot }: { dataset: number; dax: string; pivot?: Pivot }) {
  const [rows, setRows] = useState<Record<string, unknown>[]>();
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);
  const [showQuery, setShowQuery] = useState(false);
  const load = () => {
    setBusy(true);
    post<Record<string, unknown>[]>("/dax", { datasetId: dataset, query: dax })
      .then((r) => (setRows(r.map((x) => Object.fromEntries(Object.entries(x).map(([k, v]) => [short(k), v])))), setError(undefined)), (e) => setError(errorText(e)))
      .finally(() => setBusy(false));
  };
  useEffect(load, [dataset, dax]); // eslint-disable-line react-hooks/exhaustive-deps
  const table = useMemo(() => (rows && pivot ? pivotOf(rows, pivot) : undefined), [rows, pivot]);
  const columns = rows?.length ? Object.keys(rows[0]) : [];
  const num = (v: unknown) => typeof v === "number";
  const td = "border-b border-border/60 px-3 py-1 whitespace-nowrap";
  return (
    <div className="flex min-h-0 flex-1 flex-col gap-2 p-5">
      <div className="flex items-center gap-2">
        <span className="flex-1 text-[12px] text-muted-foreground tabular-nums">{rows ? `${(table ? table.lines.length : rows.length).toLocaleString()} rows` : ""}</span>
        <Button variant="ghost" size="sm" onClick={() => setShowQuery(!showQuery)}><CodeIcon /> Query</Button>
        <Button variant="ghost" size="sm" onClick={load} disabled={busy}>{busy ? <Loader2Icon className="animate-spin" /> : <RefreshCwIcon />} Refresh</Button>
      </div>
      {showQuery && <pre className="max-h-48 overflow-auto rounded-2xl border bg-muted/30 p-3 font-mono text-[11.5px]">{dax}</pre>}
      {error && <ErrorBox>{error}</ErrorBox>}
      {!rows ? (!error && <Loading />) : (
        <div className={cn("min-h-0 self-start overflow-auto rounded-xl border bg-card text-[12.5px]", busy && "opacity-70")}>
          <table className="border-collapse">
            <thead className="sticky top-0 bg-card">
              <tr>
                {(table ? [...pivot!.rows, ...table.columns.map((c) => c.label)] : columns).map((c, i) => (
                  <th key={i} className={cn("border-b-2 border-foreground/70 px-3 py-1.5 text-left font-semibold whitespace-nowrap", table && i >= pivot!.rows.length && "text-right")}>{c}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {table
                ? table.lines.map((l, n) => (
                    <tr key={n} className="hover:bg-muted/40">
                      {l.labels.map((x, i) => <td key={i} className={td}>{x}</td>)}
                      {table.columns.map((c) => <td key={c.key} className={cn(td, "text-right tabular-nums")}>{l.cells.has(c.key) ? formatValue(l.cells.get(c.key), null) : ""}</td>)}
                    </tr>
                  ))
                : rows.map((r, n) => (
                    <tr key={n} className="hover:bg-muted/40">
                      {columns.map((c) => <td key={c} className={cn(td, num(r[c]) && "text-right tabular-nums")}>{formatValue(r[c], null)}</td>)}
                    </tr>
                  ))}
            </tbody>
            {table && (
              <tfoot className="sticky bottom-0 bg-card">
                <tr>
                  {pivot!.rows.map((_, i) => <td key={i} className="border-t-2 border-foreground/70 px-3 py-1.5 font-semibold">{i === 0 ? "Total" : ""}</td>)}
                  {table.columns.map((c) => <td key={c.key} className="border-t-2 border-foreground/70 px-3 py-1.5 text-right font-semibold tabular-nums">{formatValue(table.totals.get(c.key), null)}</td>)}
                </tr>
              </tfoot>
            )}
          </table>
          {!rows.length && <div className="p-4 text-[13px] text-muted-foreground">No rows.</div>}
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------ The user's work ------------------------------------------ */

function WorkbookTab({ id, sheet }: { id: number; sheet?: string }) {
  const { rows } = useRows<{ id: number; version: number; name: string }>("workbook", { id }, { limit: 1 });
  const w = rows?.[0];
  const [chosen, setChosen] = useState(sheet);
  const [sheets, setSheets] = useState<View["sheets"]>([]);
  useEffect(() => setChosen(sheet), [sheet]);
  if (rows && !w) return <div className="p-5"><ErrorBox>No workbook {id}.</ErrorBox></div>;
  if (!w) return <Loading />;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex items-center gap-1 overflow-x-auto border-b px-3 py-1.5">
        {sheets.map((s) => (
          <button key={s.name} onClick={() => setChosen(s.name)} className={cn("shrink-0 rounded-md px-2 py-0.5 text-[12px]", (chosen ?? sheets.find((x) => !x.hidden)?.name) === s.name ? "bg-muted font-medium" : "text-muted-foreground hover:bg-muted/60")}>{s.name}</button>
        ))}
        <div className="flex-1" />
        <Button variant="ghost" size="sm" asChild><a href={`/api/workbooks/${id}/file?v=${w.version}`} download><DownloadIcon /> .xlsx</a></Button>
      </div>
      <SheetGrid workbook={id} sheet={chosen && sheets.some((s) => s.name === chosen) ? chosen : undefined} version={w.version} onSheets={(v) => setSheets(v.sheets)} />
    </div>
  );
}

function PresentationTab({ id }: { id: number }) {
  const { rows: slides } = useRows<{ id: number; hidden: number }>("slide", { presentation_id: id }, { limit: 1000 });
  const fallback = useTemplates();
  const [deck, setDeck] = useState<{ markdown: string; templates: Layout[]; slides: number[] }>();
  const [error, setError] = useState<string>();
  const [playing, setPlaying] = useState<number>();
  useEffect(() => void get<typeof deck>(`/presentations/${id}/deck`).then((d) => (setDeck(d), setError(undefined)), (e) => setError(errorText(e))), [id, slides]);
  const shown = useMemo(() => (deck ? parseSlides(deck.markdown).filter((_, n) => !slides?.find((s) => s.id === deck.slides[n])?.hidden) : []), [deck, slides]);
  const templates = deck?.templates.length ? deck.templates : fallback;
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (!deck) return <Loading />;
  return (
    <div className="min-h-0 flex-1 overflow-auto">
      <div className="flex justify-end gap-2 px-6 pt-4">
        <Button variant="outline" size="sm" asChild><a href={`/api/presentations/${id}/pdf`} download><FileTextIcon /> PDF</a></Button>
        <Button variant="outline" size="sm" asChild><a href={`/api/presentations/${id}/pptx`} download><DownloadIcon /> PowerPoint</a></Button>
      </div>
      <Preview slides={shown} templates={templates} onPresent={setPlaying} />
      {playing !== undefined && shown.length > 0 && <FullScreen slides={shown} templates={templates} start={Math.min(playing, shown.length - 1)} onClose={() => setPlaying(undefined)} />}
    </div>
  );
}

function AnalysisTab({ id }: { id: number }) {
  const { rows: tables } = useRows<TableRow>("analysis_table", { analysis_id: id }, { limit: 200 });
  const { data: columns } = useRows("analysis_column", undefined, { limit: 1 });
  if (!tables) return <Loading />;
  if (!tables.length) return <Empty icon={<FlaskConicalIcon />} title="No table yet">The assistant adds the analysis's tables.</Empty>;
  return (
    <div className="min-h-0 flex-1 overflow-auto">
      <div className="flex justify-end px-5 pt-4"><Button variant="outline" size="sm" asChild><a href={`/api/analyses/${id}/xlsx`} download><DownloadIcon /> Excel</a></Button></div>
      {[...tables].sort((a, b) => a.position - b.position).map((t) => <TableView key={t.id} table={t} version={columns} />)}
    </div>
  );
}

/* ------------------------------------------ Files ------------------------------------------ */

/** A text read from a URL: markdown drawn, CSV as a table, the rest as it is. */
function TextTab({ url, name, download }: { url: string; name: string; download?: string }) {
  const [text, setText] = useState<string>();
  const [error, setError] = useState<string>();
  useEffect(() => {
    setText(undefined);
    fetch(url).then(async (r) => (r.ok ? setText(await r.text()) : setError((await r.text()) || `Error ${r.status}`)), (e) => setError(errorText(e)));
  }, [url]);
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (text === undefined) return <Loading />;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {download && <div className="flex justify-end px-5 pt-3"><Button variant="ghost" size="sm" asChild><a href={download} download><DownloadIcon /> Download</a></Button></div>}
      <TextBody text={text} name={name} />
    </div>
  );
}

function TextBody({ text, name }: { text: string; name: string }) {
  if (/\.(md|markdown)$/i.test(name)) return <div className="min-h-0 flex-1 overflow-auto p-6 text-[14px]"><Markdown>{text}</Markdown></div>;
  if (/\.(csv|tsv)$/i.test(name)) return <CsvTable text={text} tab={/\.tsv$/i.test(name)} />;
  let shown = text;
  if (/\.json$/i.test(name)) try { shown = JSON.stringify(JSON.parse(text), null, 2); } catch {}
  return <pre className="min-h-0 flex-1 overflow-auto p-5 font-mono text-[12px] whitespace-pre-wrap">{shown.length > 400_000 ? `${shown.slice(0, 400_000)}\n…` : shown}</pre>;
}

function CsvTable({ text, tab }: { text: string; tab: boolean }) {
  const rows = useMemo(() => {
    const lines = text.replace(/^\uFEFF/, "").split(/\r?\n/).filter(Boolean).slice(0, 1001);
    const sep = tab ? "\t" : [";", ",", "\t"].sort((a, b) => (lines[0] ?? "").split(b).length - (lines[0] ?? "").split(a).length)[0];
    return lines.map((l) => l.split(sep).map((c) => c.replace(/^"(.*)"$/, "$1").replace(/""/g, '"')));
  }, [text, tab]);
  return (
    <div className="min-h-0 flex-1 overflow-auto p-5">
      <table className="border-collapse text-[12.5px]">
        <thead className="sticky top-0 bg-card"><tr>{rows[0]?.map((c, i) => <th key={i} className="border-b-2 border-foreground/70 px-3 py-1.5 text-left font-semibold whitespace-nowrap">{c}</th>)}</tr></thead>
        <tbody>{rows.slice(1).map((r, n) => <tr key={n} className="hover:bg-muted/40">{r.map((c, i) => <td key={i} className="border-b border-border/60 px-3 py-1 whitespace-nowrap">{c}</td>)}</tr>)}</tbody>
      </table>
      {rows.length > 1000 && <div className="py-2 text-[12px] text-muted-foreground">The first 1,000 rows only.</div>}
    </div>
  );
}

/** A file of the app: a picture, a PDF, a text, or anything else as markdown. */
function FileTab({ file }: { file: { id: string; name: string; type: string } }) {
  const bar = <div className="flex justify-end px-5 pt-3"><Button variant="ghost" size="sm" asChild><a href={fileUrl(file.id)} download={file.name}><DownloadIcon /> {file.name}</a></Button></div>;
  if (IMAGE_FILE.test(file.name) || file.type.startsWith("image/")) return <div className="flex min-h-0 flex-1 flex-col">{bar}<div className="min-h-0 flex-1 overflow-auto p-5"><img src={fileUrl(file.id)} alt={file.name} className="max-w-full rounded-xl border" /></div></div>;
  if (/\.pdf$/i.test(file.name)) return <iframe title={file.name} src={`${fileUrl(file.id)}?inline=1`} className="min-h-0 w-full flex-1 border-0" />;
  if (TEXT_FILE.test(file.name)) return <TextTab url={`${fileUrl(file.id)}?inline=1`} name={file.name} download={fileUrl(file.id)} />;
  return <TextTab url={`${fileUrl(file.id)}/markdown`} name="file.md" download={fileUrl(file.id)} />;
}

/** A folder of the computer, browsed here (a click on a file opens it in a tab). */
function FolderTab({ folder, path, onOpen }: { folder: string; path: string; onOpen: (t: ViewTab) => void }) {
  const [at, setAt] = useState(path);
  const [list, setList] = useState<ComputerEntry[]>();
  const [error, setError] = useState<string>();
  useEffect(() => setAt(path), [path]);
  useEffect(() => {
    setList(undefined);
    listComputer(folder, at, 1).then((r) => (setList(r.entries), setError(undefined)), (e) => setError(errorText(e)));
  }, [folder, at]);
  const crumbs = at.split("/").filter(Boolean);
  return (
    <div className="min-h-0 flex-1 overflow-auto p-5">
      <div className="mb-3 flex flex-wrap items-center gap-1 text-[13px]">
        <button onClick={() => setAt("")} className="font-medium hover:underline">{folder}</button>
        {crumbs.map((c, i) => (
          <span key={i} className="flex items-center gap-1">
            <ChevronRightIcon className="size-3.5 text-muted-foreground" />
            <button onClick={() => setAt(crumbs.slice(0, i + 1).join("/"))} className="hover:underline">{c}</button>
          </span>
        ))}
      </div>
      {error && <ErrorBox>{error}</ErrorBox>}
      {!list && !error && <Loading />}
      {list && (
        <div className="flex flex-col">
          {list.map((e) => {
            const name = e.path.split("/").pop()!;
            return (
              <button key={e.path} onClick={() => (e.dir ? setAt(e.path) : onOpen({ id: newTabId(), kind: "folder_file", title: name, folder, path: e.path }))} className="flex items-center gap-2 rounded-lg px-2 py-1 text-left text-[13px] hover:bg-muted [&_svg]:size-4 [&_svg]:shrink-0 [&_svg]:text-muted-foreground">
                {e.dir ? <FolderIcon /> : <FileIcon />}
                <span className="min-w-0 flex-1 truncate">{name}</span>
                {!e.dir && e.size !== undefined && <span className="text-[11.5px] text-muted-foreground tabular-nums">{e.size > 1e6 ? `${(e.size / 1e6).toFixed(1)} MB` : `${Math.max(1, Math.round(e.size / 1e3))} kB`}</span>}
              </button>
            );
          })}
          {!list.length && <div className="text-[13px] text-muted-foreground">Empty folder.</div>}
        </div>
      )}
    </div>
  );
}

/** Office files of the computer read as markdown by the server (sent once per version of the file). */
const converted = new Map<string, Promise<string>>();

/** A file of the computer: read by this browser (the server converts Office files and PDFs' text when needed). */
function ComputerFileTab({ folder, path }: { folder: string; path: string }) {
  const [view, setView] = useState<{ blob: Blob; url: string; text?: string }>();
  const [error, setError] = useState<string>();
  const name = path.split("/").pop() ?? path;
  useEffect(() => {
    let url = "";
    setView(undefined);
    setError(undefined);
    computerBlob(folder, path).then(async (f) => {
      url = URL.createObjectURL(f);
      if (TEXT_FILE.test(name)) return setView({ blob: f, url, text: await f.text() });
      if (IMAGE_FILE.test(name) || /\.pdf$/i.test(name)) return setView({ blob: f, url });
      const key = `${folder}/${path}:${f.size}:${f.lastModified}`;
      if (!converted.has(key)) converted.set(key, upload(f, name).then((ref) => fetch(`${fileUrl(ref.id)}/markdown`)).then(async (r) => (r.ok ? r.text() : Promise.reject(new Error((await r.text()) || `Error ${r.status}`)))));
      setView({ blob: f, url, text: await converted.get(key)! });
    }).catch((e) => setError(errorText(e)));
    return () => void (url && URL.revokeObjectURL(url));
  }, [folder, path]); // eslint-disable-line react-hooks/exhaustive-deps
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (!view) return <Loading />;
  if (IMAGE_FILE.test(name)) return <div className="min-h-0 flex-1 overflow-auto p-5"><img src={view.url} alt={name} className="max-w-full rounded-xl border" /></div>;
  if (/\.pdf$/i.test(name)) return <iframe title={name} src={view.url} className="min-h-0 w-full flex-1 border-0" />;
  return <TextBody text={view.text ?? ""} name={TEXT_FILE.test(name) ? name : "file.md"} />;
}
