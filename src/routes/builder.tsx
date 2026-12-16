/**
 * Builder: the user drops a .pbix; it becomes their report (its definition as rows of the database), imported
 * privately into their My workspace and embedded — to look at, or to change by hand in Power BI's editor (Edit). The
 * assistant changes its rows (every option of Power BI Desktop: pages, visuals, formatting, conditional formatting,
 * bookmarks, report measures — never the model); each change is written back to Power BI and the report reloads. The
 * .pbix downloaded is made from the rows, its connection to the model kept.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { BarChart3Icon, BlocksIcon, DatabaseIcon, DownloadIcon, EyeIcon, FileJsonIcon, LibraryIcon, Loader2Icon, PencilRulerIcon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowChecklist, RowPicker, useElement } from "@/components/pickers";
import { Empty, ErrorBox, Pills } from "@/components/common";
import { Button } from "@/components/ui/button";
import { ReportFrame } from "@/features/views/report-view";
import { ModelView } from "@/features/views/model-view";
import { StructureView } from "@/features/views/structure-view";
import { captureView, showView, useEmbed, type Report } from "@/features/powerbi/embed";
import { reportActions } from "@/tools/browser/report-actions";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { errorText, get, post } from "@/lib/api";
import { db, dbChanged, embedRef, type ReportRow } from "@/lib/db";
import { keepFile, useLocal } from "@/lib/store";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/builder")({ component: Builder, validateSearch: screenSearch });

type TabId = "report" | "structure" | "model" | "references";
const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

function Drop({ onFiles, busy }: { onFiles: (f: FileList | File[]) => void; busy: boolean }) {
  const input = useRef<HTMLInputElement>(null);
  const [over, setOver] = useState(false);
  return (
    <div
      onDragOver={(e) => (e.preventDefault(), setOver(true))}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => (e.preventDefault(), setOver(false), e.dataTransfer.files.length && onFiles(e.dataTransfer.files))}
      className={cn("m-6 flex flex-1 flex-col items-center justify-center gap-3 rounded-3xl border-2 border-dashed p-10 text-center", over ? "border-primary bg-primary/5" : "border-border")}
    >
      <BlocksIcon className="size-8 text-muted-foreground" />
      <div className="text-[16px] font-semibold">Drop a Power BI file (.pbix)</div>
      <div className="max-w-md text-[13px] text-muted-foreground">A report connected to a semantic model (the Build permission is enough). It is shown here as Power BI draws it; the assistant changes it with every option of Power BI Desktop; you download it with its connection kept. Or ask the assistant for a new report on a model of the library.</div>
      <input ref={input} type="file" hidden accept=".pbix" onChange={(e) => e.target.files?.length && onFiles(e.target.files)} />
      <Button variant="dark" size="sm" disabled={busy} onClick={() => input.current?.click()}>{busy ? <Loader2Icon className="animate-spin" /> : <UploadIcon />} Choose a .pbix</Button>
    </div>
  );
}

/** Whether the report is being written to Power BI (after a change of its rows), and why it could not be. */
function usePushStatus(id: number | undefined, onWritten: () => void) {
  const [status, setStatus] = useState<{ writing: boolean; error?: string }>({ writing: false });
  const was = useRef(false);
  const written = useRef(onWritten);
  written.current = onWritten;
  useEffect(() => {
    if (!id) return;
    let stop = false;
    const tick = async () => {
      const s = await get<{ writing: boolean; error?: string }>(`/reports/${id}/status`).catch(() => undefined);
      if (stop || !s) return;
      setStatus(s);
      if (was.current && !s.writing && !s.error) written.current();
      was.current = s.writing;
    };
    void tick();
    const t = setInterval(tick, 2500);
    return () => ((stop = true), clearInterval(t));
  }, [id]);
  return status;
}

function Builder() {
  const { rows, current, select } = useElement<ReportRow>("builder", "report", { kind: "pbix" });
  const [tab, setTab] = useState<TabId>("report");
  const [mode, setMode] = useState<"view" | "edit">("view");
  const [reload, setReload] = useState(0);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string>();
  const [creating, setCreating] = useState(false);
  const [references, setReferences] = useLocal<number[]>(`builder:references:${current?.id ?? "none"}`, []);
  const ref = useMemo(() => embedRef(current), [current?.pbi_id, current?.workspace_id]); // eslint-disable-line react-hooks/exhaustive-deps
  const embed = useEmbed(ref, reload, mode);
  const reportRef = useRef<Report | undefined>(undefined);
  reportRef.current = embed.report;
  const status = usePushStatus(current?.id, () => setReload((n) => n + 1));

  // A change saved in Power BI's editor: read back into the rows (the assistant and the .pbix then have it).
  useEffect(() => {
    const r = embed.report;
    if (!r || mode !== "edit" || !current) return;
    const saved = () => tell(post(`/library/reports/${current.id}/refresh`, {}).then(() => (dbChanged(), toast.success("Saved: the report's rows follow."))));
    r.on("saved", saved);
    return () => r.off("saved", saved);
  }, [embed.report, mode, current?.id]); // eslint-disable-line react-hooks/exhaustive-deps

  const add = async (files: FileList | File[]) => {
    const f = Array.from(files).find((x) => /\.pbix$/i.test(x.name));
    if (!f) return void toast.error("Drop a .pbix file.");
    setBusy(true);
    setError(undefined);
    try {
      const file = await keepFile(f, f.name);
      const r = await post<{ id: number }>("/builder/reports", { fileId: file.id, name: f.name });
      dbChanged();
      select(r.id);
      setCreating(false);
      setTab("report");
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  };

  const shown = creating ? undefined : current;
  const chat = useChat({
    screen: "builder",
    item: shown ? { kind: "report", id: shown.id } : undefined,
    scope: () => ({ inspirations: references.map((id) => ({ kind: "report" as const, id })) }),
    actions: () => reportActions(() => reportRef.current, embed.ready),
    onEffect: (name, data) => {
      if (name === "reload") setReload((n) => n + 1);
      const it = data as { kind?: string; id?: number };
      if (name === "item" && it?.kind === "report" && it.id) (setCreating(false), select(it.id));
    },
    view: () => captureView(reportRef.current),
    restoreView: (state) => showView(() => reportRef.current, ref!.id, embed.ready, state),
  });

  return (
    <Workspace
      screen="builder"
      title="Builder"
      item={<RowPicker rows={rows} current={shown} onSelect={(id) => (setCreating(false), select(id))} onCreate={() => setCreating(true)} createLabel="Open another .pbix…" onRename={(r, name) => tell(db.update("report", r.id, { name }))} onDelete={(r) => tell(db.remove("report", r.id))} empty="No report" library="report" />}
      actions={
        shown && (
          <>
            {status.writing && <span className="flex items-center gap-1.5 text-[12px] text-muted-foreground"><Loader2Icon className="size-3.5 animate-spin" /> Writing to Power BI…</span>}
            <Pills value={mode} onChange={setMode} options={[{ id: "view", label: "View", icon: <EyeIcon /> }, { id: "edit", label: "Edit", icon: <PencilRulerIcon /> }]} />
            <Button variant="dark" size="sm" asChild><a href={`/api/reports/${shown.id}/pbix`} download><DownloadIcon /> Download .pbix</a></Button>
          </>
        )
      }
      tabs={shown ? [{ id: "report", label: "Report", icon: <BarChart3Icon /> }, { id: "structure", label: "Structure", icon: <FileJsonIcon /> }, { id: "model", label: "Semantic model", icon: <DatabaseIcon /> }, { id: "references", label: "References", icon: <LibraryIcon />, count: references.length || undefined }] : undefined}
      tab={tab}
      onTab={setTab}
      scroll={false}
      chat={<ChatPanel chat={chat} screen="builder" itemLabel={(x) => rows.find((d) => String(d.id) === x)?.name} placeholder={shown ? "Describe the page to build, or drop a screenshot to redo…" : "Drop a .pbix, or ask for a new report on a model…"} suggestions={["Build an overview page with the key figures", "Redo the page of this screenshot (attach it)", "Make this page look like my reference report"]} />}
    >
      {!shown ? (
        <div className="flex min-h-0 flex-1 flex-col">
          {error && <div className="mx-6 mt-6"><ErrorBox>{error}</ErrorBox></div>}
          <Drop onFiles={(f) => void add(f)} busy={busy} />
        </div>
      ) : (
        <>
          <div className={cn("min-h-0 flex-1 flex-col", tab === "report" ? "flex" : "hidden")}>
            {status.error && <div className="mx-3 mt-3"><ErrorBox>Power BI refused the last change: {status.error}</ErrorBox></div>}
            {mode === "edit" && <div className="mx-3 mt-3 rounded-2xl bg-muted/50 px-4 py-2 text-[12.5px]">Power BI's editor: what you save here is read back into the report's rows. The assistant's changes reload the report (unsaved edits are lost).</div>}
            {!ref ? <Empty icon={<Loader2Icon className="animate-spin" />} title="Opening the report in Power BI…">The file is imported into your My workspace (private) to be shown here.</Empty> : <ReportFrame embed={embed} refOf={ref} />}
          </div>
          {tab === "structure" && <div className="min-h-0 flex-1"><StructureView reportId={shown.id} detail={shown.detail} editable /></div>}
          {tab === "model" && <div className="min-h-0 flex-1"><ModelView datasetId={shown.dataset_id} /></div>}
          {tab === "references" && <div className="min-h-0 flex-1 overflow-auto"><RowChecklist table="report" where={{ kind: "library" }} ids={references} setIds={setReferences} title="Reference reports" hint="The assistant takes them as inspiration (layout, visuals, style), read only: their rows, and what they show." /></div>}
        </>
      )}
    </Workspace>
  );
}
