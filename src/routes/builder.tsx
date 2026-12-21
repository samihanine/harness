/**
 * Builder: a report is a folder of PBIR files — a `.Report` folder of the user's computer (opened here: the browser
 * keeps the access, read and write), or one an assistant made on the server. The assistant lists, reads and changes
 * its JSON files; the folder is shown embedded as Power BI draws it (a private copy in My workspace, imported again
 * when the files change — by the assistant, Power BI Desktop or an editor), and Power BI's editor (Edit) saves back
 * into the folder. The .pbix downloaded is made from the files, its connection to the model kept.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { BarChart3Icon, BlocksIcon, DatabaseIcon, DownloadIcon, EyeIcon, FileJsonIcon, FolderOpenIcon, FolderPlusIcon, KeyRoundIcon, LibraryIcon, Loader2Icon, PencilRulerIcon, RefreshCwIcon, SaveIcon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import type { FileContent } from "@shared/folders";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowChecklist, RowPicker, useElement } from "@/components/pickers";
import { Empty, ErrorBox, Pills } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { ReportFrame } from "@/features/views/report-view";
import { ModelView } from "@/features/views/model-view";
import { FilesView } from "@/features/folder/files-view";
import { access, allFiles, applyToFolder, askAccess, folderActions, folderSignature, foldersSupported, keepHandle, pickFolder, writeNewReport } from "@/features/folder";
import { captureView, showView, useEmbed, type Report } from "@/features/powerbi/embed";
import { reportActions } from "@/tools/browser/report-actions";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { api, download, errorText, get, post } from "@/lib/api";
import { db, dbChanged, embedRef, useRows, type DatasetRow, type ReportRow } from "@/lib/db";
import { keepFile, useLocal } from "@/lib/store";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/builder")({ component: Builder, validateSearch: screenSearch });

type TabId = "report" | "files" | "model" | "references";
type Access = "granted" | "prompt" | "denied" | "none" | "server" | "checking";
const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));
const selectClass = "h-9 rounded-xl border bg-background px-3 text-[13px]";

/** Opening or making a report: a .Report folder of the computer, a new one, or a dropped .pbix (made a folder on the server). */
function Start({ onOpened }: { onOpened: (id: number) => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState<string>();
  const [error, setError] = useState<string>();
  const [name, setName] = useState("New report");
  const [datasetId, setDatasetId] = useState<number>();
  const { rows: datasets } = useRows<DatasetRow>("dataset", undefined, { limit: 500 });
  const supported = foldersSupported();

  const run = async (label: string, job: () => Promise<number | undefined>) => {
    setBusy(label);
    setError(undefined);
    try {
      const id = await job();
      if (id) (dbChanged(), onOpened(id));
    } catch (e) {
      if ((e as Error)?.name !== "AbortError") setError(errorText(e));
    } finally {
      setBusy(undefined);
    }
  };
  const open = () =>
    run("open", async () => {
      const { report, reports } = await pickFolder();
      if (!report) throw new Error(reports.length ? `This folder holds several reports (${reports.join(", ")}): choose one of them.` : "No .Report folder here: choose the .Report folder of a Power BI project (saved as .pbip), or make a new report.");
      const { id } = await post<{ id: number }>("/builder/folders", { name: report.name.replace(/\.Report$/i, ""), folder: report.name });
      await keepHandle(id, report);
      return id;
    });
  const create = () =>
    run("new", async () => {
      if (!datasetId) throw new Error("Choose the semantic model of the report.");
      const { parent } = await pickFolder();
      const made = await post<{ folder: string; files: FileContent[]; pbip: FileContent }>("/builder/new", { name, datasetId });
      const dir = await writeNewReport(parent, made);
      const { id } = await post<{ id: number }>("/builder/folders", { name, folder: made.folder, datasetId });
      await keepHandle(id, dir);
      return id;
    });
  const drop = (files: FileList | null) =>
    run("pbix", async () => {
      const f = Array.from(files ?? []).find((x) => /\.pbix$/i.test(x.name));
      if (!f) throw new Error("Choose a .pbix file.");
      const file = await keepFile(f, f.name);
      return (await post<{ id: number }>("/builder/pbix", { fileId: file.id, name: f.name })).id;
    });

  return (
    <div className="flex min-h-0 flex-1 flex-col items-center justify-center gap-6 overflow-auto p-8">
      <div className="text-center">
        <BlocksIcon className="mx-auto mb-2 size-8 text-muted-foreground" />
        <div className="text-[16px] font-semibold">A Power BI report is a folder</div>
        <div className="mx-auto mt-1 max-w-lg text-[13px] text-muted-foreground">Save your report as a Power BI project (.pbip) in Power BI Desktop, then open its .Report folder here: the assistant reads and changes its files, you see it as Power BI draws it, and Power BI Desktop opens the same folder.</div>
      </div>
      {!supported && <ErrorBox>This browser cannot open folders of your computer: use Microsoft Edge or Google Chrome.</ErrorBox>}
      {error && <ErrorBox>{error}</ErrorBox>}
      <div className="grid w-full max-w-3xl gap-4 md:grid-cols-2">
        <div className="flex flex-col gap-3 rounded-3xl border p-5">
          <div className="flex items-center gap-2 font-semibold"><FolderOpenIcon className="size-4" /> Open a .Report folder</div>
          <div className="flex-1 text-[12.5px] text-muted-foreground">The folder of a report saved as a Power BI project (or the folder holding it). The browser asks for read and write access, kept for the next times.</div>
          <Button variant="dark" size="sm" disabled={!supported || !!busy} onClick={open}>{busy === "open" ? <Loader2Icon className="animate-spin" /> : <FolderOpenIcon />} Choose the folder…</Button>
        </div>
        <div className="flex flex-col gap-3 rounded-3xl border p-5">
          <div className="flex items-center gap-2 font-semibold"><FolderPlusIcon className="size-4" /> New report in a folder</div>
          <Input value={name} onChange={(e) => setName(e.target.value)} placeholder="Report name" />
          <select className={selectClass} value={datasetId ?? ""} onChange={(e) => setDatasetId(Number(e.target.value) || undefined)}>
            <option value="">Semantic model…</option>
            {(datasets ?? []).map((d) => <option key={d.id} value={d.id}>{d.name}</option>)}
          </select>
          <Button variant="dark" size="sm" disabled={!supported || !!busy || !name.trim()} onClick={create}>{busy === "new" ? <Loader2Icon className="animate-spin" /> : <FolderPlusIcon />} Choose where to make it…</Button>
        </div>
      </div>
      <div className="text-[12.5px] text-muted-foreground">
        Or{" "}
        <button className="underline" disabled={!!busy} onClick={() => input.current?.click()}>{busy === "pbix" ? "reading the .pbix…" : "start from a .pbix"}</button> (made a folder you can save on your computer), or ask the assistant for a new report on a model.
        <input ref={input} type="file" hidden accept=".pbix" onChange={(e) => drop(e.target.files)} />
      </div>
    </div>
  );
}

/** The access to the report's folder (a folder of the computer needs the browser's permission, given again with a click). */
function useAccess(report: ReportRow | undefined) {
  const [state, setState] = useState<Access>("checking");
  const check = useCallback(async () => {
    if (!report) return;
    if (report.folder_place === "server") return setState("server");
    setState(await access(report.id).catch(() => "none" as const));
  }, [report?.id, report?.folder_place]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => void check(), [check]);
  return { state, check };
}

function Builder() {
  const { rows, current, select } = useElement<ReportRow>("builder", "report", { kind: "pbix" });
  const [tab, setTab] = useState<TabId>("report");
  const [mode, setMode] = useState<"view" | "edit">("view");
  const [reload, setReload] = useState(0);
  const [files, setFiles] = useState(0);
  const [creating, setCreating] = useState(false);
  const [status, setStatus] = useState<{ previewing: boolean; error?: string }>({ previewing: false });
  const [busy, setBusy] = useState<string>();
  const [references, setReferences] = useLocal<number[]>(`builder:references:${current?.id ?? "none"}`, []);
  const { rows: datasets } = useRows<DatasetRow>("dataset", undefined, { limit: 500 });
  const shown = creating ? undefined : current;
  const acc = useAccess(shown);
  const ready = acc.state === "granted" || acc.state === "server";
  const ref = useMemo(() => embedRef(shown), [shown?.pbi_id, shown?.workspace_id]); // eslint-disable-line react-hooks/exhaustive-deps
  const embed = useEmbed(ref, reload, mode);
  const reportRef = useRef<Report | undefined>(undefined);
  reportRef.current = embed.report;

  /** The folder's files: read here (the user's folder), or on the server. */
  const filesOf = useCallback(async (r: ReportRow) => (r.folder_place === "server" ? get<FileContent[]>(`/builder/reports/${r.id}/files`) : allFiles(r.id)), []);

  /** Shows the folder in Power BI (imported again only when its files changed). */
  const preview = useCallback(async (r: ReportRow) => {
    setStatus((s) => ({ ...s, previewing: true }));
    try {
      const out = await post<{ imported: boolean }>(`/builder/reports/${r.id}/preview`, { files: r.folder_place === "server" ? undefined : await allFiles(r.id) });
      if (out.imported) (dbChanged(), setReload((n) => n + 1));
      setStatus({ previewing: false });
    } catch (e) {
      setStatus({ previewing: false, error: errorText(e) });
    }
  }, []);

  // The folder watched: a change (the assistant, Power BI Desktop, an editor) is shown again.
  const signature = useRef<string>(undefined);
  const wasPreviewing = useRef(false);
  const [legacy, setLegacy] = useState(false);
  useEffect(() => {
    signature.current = undefined;
    if (!shown || !ready) return;
    let stop = false;
    const tick = async () => {
      if (document.hidden) return;
      const sig = shown.folder_place === "server" ? undefined : await folderSignature(shown.id).catch(() => undefined);
      if (stop) return;
      if (shown.folder_place === "server") {
        const s = await get<{ previewing: boolean; error?: string }>(`/builder/reports/${shown.id}/status`).catch(() => undefined);
        if (!s || stop) return;
        if (wasPreviewing.current && !s.previewing && !s.error) (dbChanged(), setReload((n) => n + 1));
        wasPreviewing.current = s.previewing;
        setStatus(s);
        if (signature.current === undefined) ((signature.current = "server"), void preview(shown));
        return;
      }
      if (sig === undefined || sig === signature.current) return;
      setLegacy(/(^|\|)report\.json:/.test(sig) && !sig.includes("definition/"));
      const first = signature.current === undefined;
      signature.current = sig;
      if (!first) setFiles((n) => n + 1);
      await preview(shown);
    };
    void tick();
    const t = setInterval(tick, 3000);
    return () => ((stop = true), clearInterval(t));
  }, [shown?.id, ready]); // eslint-disable-line react-hooks/exhaustive-deps

  // A save in Power BI's editor: written back into the folder.
  useEffect(() => {
    const r = embed.report;
    if (!r || mode !== "edit" || !shown) return;
    const saved = () =>
      tell(
        (async () => {
          const current = shown.folder_place === "server" ? undefined : await allFiles(shown.id);
          const out = await post<{ files: FileContent[]; removed: string[] }>(`/builder/reports/${shown.id}/pull`, { files: current });
          if (shown.folder_place !== "server") await applyToFolder(shown.id, out);
          setFiles((n) => n + 1);
          toast.success(`Saved into the folder (${out.files.length + out.removed.length} file${out.files.length + out.removed.length === 1 ? "" : "s"}).`);
        })(),
      );
    r.on("saved", saved);
    return () => r.off("saved", saved);
  }, [embed.report, mode, shown?.id]); // eslint-disable-line react-hooks/exhaustive-deps

  const downloadPbix = async () => {
    if (!shown) return;
    setBusy("pbix");
    try {
      const blob = await api<Blob>(`/builder/reports/${shown.id}/pbix`, { json: { files: shown.folder_place === "server" ? undefined : await allFiles(shown.id) } });
      download(blob, `${shown.name}.pbix`);
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(undefined);
    }
  };

  /** A report of the server saved in a folder of the computer (then changed there). */
  const saveToComputer = async () => {
    if (!shown) return;
    setBusy("save");
    try {
      const { parent } = await pickFolder();
      const all = await get<FileContent[]>(`/builder/reports/${shown.id}/files`);
      const folder = `${shown.name.replace(/[\\/:*?"<>|]/g, "_")}.Report`;
      const pbip = { path: `${folder.replace(/\.Report$/, "")}.pbip`, text: JSON.stringify({ $schema: "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json", version: "1.0", artifacts: [{ report: { path: folder } }], settings: { enableAutoRecovery: true } }, null, 2) };
      const dir = await writeNewReport(parent, { folder, files: all, pbip });
      await keepHandle(shown.id, dir);
      await post(`/builder/reports/${shown.id}/folder`, { folder });
      dbChanged();
      toast.success(`Saved in ${parent.name}/${folder}: open ${pbip.path} in Power BI Desktop.`);
    } catch (e) {
      if ((e as Error)?.name !== "AbortError") toast.error(errorText(e));
    } finally {
      setBusy(undefined);
    }
  };

  const convert = () =>
    tell(
      (async () => {
        const out = await post<{ files: FileContent[]; removed: string[] }>("/builder/convert", { files: await allFiles(shown!.id) });
        await applyToFolder(shown!.id, out);
        setFiles((n) => n + 1);
        toast.success("Converted to PBIR.");
      })(),
    );

  const chat = useChat({
    screen: "builder",
    item: shown ? { kind: "report", id: shown.id } : undefined,
    scope: () => ({ inspirations: references.map((id) => ({ kind: "report" as const, id })) }),
    actions: () => ({ ...reportActions(() => reportRef.current, embed.ready), ...folderActions(() => setFiles((n) => n + 1)) }),
    onEffect: (name, data) => {
      if (name === "reload") (dbChanged(), setReload((n) => n + 1));
      if (name === "files") setFiles((n) => n + 1);
      if (name === "report_error") setStatus({ previewing: false, error: (data as { error?: string })?.error });
      const it = data as { kind?: string; id?: number };
      if (name === "item" && it?.kind === "report" && it.id) (setCreating(false), select(it.id));
    },
    view: () => captureView(reportRef.current),
    restoreView: (state) => showView(() => reportRef.current, ref!.id, embed.ready, state),
  });

  const localModel = status.error && /choose the published semantic model/i.test(status.error);

  return (
    <Workspace
      screen="builder"
      title="Builder"
      item={<RowPicker rows={rows} current={shown} onSelect={(id) => (setCreating(false), select(id))} onCreate={() => setCreating(true)} createLabel="Open or make another report…" onRename={(r, name) => tell(db.update("report", r.id, { name }))} onDelete={(r) => tell(db.remove("report", r.id))} empty="No report" library="report" />}
      actions={
        shown && (
          <>
            {status.previewing && <span className="flex items-center gap-1.5 text-[12px] text-muted-foreground"><Loader2Icon className="size-3.5 animate-spin" /> Showing in Power BI…</span>}
            <span className="hidden max-w-[220px] truncate text-[12px] text-muted-foreground 2xl:inline" title={shown.folder ?? ""}>{shown.folder_place === "server" ? "On the server" : `📁 ${shown.folder}`}</span>
            <Button variant="ghost" size="sm" disabled={!ready || status.previewing} onClick={() => tell(preview(shown))} title="Show the folder again in Power BI"><RefreshCwIcon /></Button>
            <Pills value={mode} onChange={setMode} options={[{ id: "view", label: "View", icon: <EyeIcon /> }, { id: "edit", label: "Edit", icon: <PencilRulerIcon /> }]} />
            {shown.folder_place === "server" && <Button variant="outline" size="sm" disabled={!!busy || !foldersSupported()} onClick={saveToComputer}>{busy === "save" ? <Loader2Icon className="animate-spin" /> : <SaveIcon />} Save on my computer</Button>}
            <Button variant="dark" size="sm" disabled={!ready || !!busy} onClick={downloadPbix}>{busy === "pbix" ? <Loader2Icon className="animate-spin" /> : <DownloadIcon />} .pbix</Button>
          </>
        )
      }
      tabs={shown ? [{ id: "report", label: "Report", icon: <BarChart3Icon /> }, { id: "files", label: "Files", icon: <FileJsonIcon /> }, { id: "model", label: "Semantic model", icon: <DatabaseIcon /> }, { id: "references", label: "References", icon: <LibraryIcon />, count: references.length || undefined }] : undefined}
      tab={tab}
      onTab={setTab}
      scroll={false}
      chat={<ChatPanel chat={chat} screen="builder" itemLabel={(x) => rows.find((d) => String(d.id) === x)?.name} placeholder={shown ? "Describe the page to build, or drop a screenshot to redo…" : "Open a .Report folder, or ask for a new report on a model…"} suggestions={["Build an overview page with the key figures", "Redo the page of this screenshot (attach it)", "Make this page look like my reference report"]} />}
    >
      {!shown ? (
        <Start onOpened={(id) => (setCreating(false), setTab("report"), select(id))} />
      ) : !ready ? (
        <Empty icon={acc.state === "checking" ? <Loader2Icon className="animate-spin" /> : <KeyRoundIcon />} title={acc.state === "checking" ? "Opening the folder…" : acc.state === "none" ? "This browser has not opened this folder" : "Allow access to the report's folder"}>
          {acc.state === "prompt" && (
            <div className="flex flex-col items-center gap-3">
              <span>The browser asks again for the access to {shown.folder} (read and write) after a while.</span>
              <Button variant="dark" size="sm" onClick={() => tell(askAccess(shown.id).then(() => acc.check()))}><KeyRoundIcon /> Allow access</Button>
            </div>
          )}
          {(acc.state === "none" || acc.state === "denied") && <span>Open {shown.folder} again: “Open or make another report…” in the menu above.</span>}
        </Empty>
      ) : (
        <div className="relative flex min-h-0 flex-1 flex-col">
          {/* The report stays shown under the other tabs (they lie over it, never hiding it: a hidden Power BI report can
              come back blank). */}
          <div className="flex min-h-0 flex-1 flex-col">
            {legacy && (
              <div className="mx-3 mt-3 flex items-center gap-3 rounded-2xl bg-muted/50 px-4 py-2 text-[12.5px]">
                <span className="flex-1">This report is in the old format (one report.json): the assistant edits the PBIR format (one file per page and visual), which Power BI Desktop opens as well.</span>
                <Button variant="outline" size="sm" onClick={convert}><UploadIcon /> Convert to PBIR</Button>
              </div>
            )}
            {status.error && (
              <div className="mx-3 mt-3 flex flex-col gap-2">
                <ErrorBox>{status.error}</ErrorBox>
                {localModel && (
                  <select className={cn(selectClass, "self-start")} value={shown.dataset_id ?? ""} onChange={(e) => tell(post(`/builder/reports/${shown.id}/model`, { datasetId: Number(e.target.value) || null }).then(() => (dbChanged(), preview({ ...shown, dataset_id: Number(e.target.value) }))))}>
                    <option value="">The semantic model it stands for…</option>
                    {(datasets ?? []).map((d) => <option key={d.id} value={d.id}>{d.name}</option>)}
                  </select>
                )}
              </div>
            )}
            {mode === "edit" && <div className="mx-3 mt-3 rounded-2xl bg-muted/50 px-4 py-2 text-[12.5px]">Power BI's editor: what you save here is written into the folder. A change of the files (the assistant's) reloads the report: unsaved edits are lost.</div>}
            {!ref ? <Empty icon={<Loader2Icon className="animate-spin" />} title="Showing the folder in Power BI…">Its files are imported into your My workspace (private) to be drawn here.</Empty> : <ReportFrame embed={embed} refOf={ref} active={tab === "report"} />}
          </div>
          {tab === "files" && <div className="absolute inset-0 z-20 flex flex-col bg-card"><div className="min-h-0 flex-1"><FilesView load={() => filesOf(shown)} version={files} /></div></div>}
          {tab === "model" && <div className="absolute inset-0 z-20 flex flex-col bg-card"><div className="min-h-0 flex-1"><ModelView datasetId={shown.dataset_id} /></div></div>}
          {tab === "references" && <div className="absolute inset-0 z-20 flex flex-col overflow-auto bg-card"><RowChecklist table="report" where={{ kind: "library" }} ids={references} setIds={setReferences} title="Reference reports" hint="The assistant takes them as inspiration (layout, visuals, style), read only: their rows, and what they show." /></div>}
        </div>
      )}
    </Workspace>
  );
}
