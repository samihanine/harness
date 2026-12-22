/**
 * A report folder (`.Report`): its PBIR files shown as Power BI draws them (a private copy in My workspace, imported
 * again when they change), edited in Power BI's own editor (a save there is written back into the folder), its files,
 * its semantic model.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Loader2Icon, RefreshCwIcon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import type { FileContent } from "@shared/folders";
import { baseName } from "@shared/files";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { useEmbed, type Report } from "@/features/powerbi/embed";
import { ModelView } from "@/features/views/model-view";
import { ReportFrame } from "@/features/views/report-view";
import { errorText, get, post } from "@/lib/api";
import { embedRef, useRows, type DatasetRow, type ReportRow } from "@/lib/db";
import { at, projectsChanged } from "@/lib/projects";
import { ExportButton, FileBar, tell, Views, type ViewerProps } from "./common";
import { FilesView } from "./report-files";
import { onReportNote, registerReport } from "./reports";

type State = { report: ReportRow; dataset: { id: number; name: string } | { error: string }; legacy: boolean; previewing: boolean; error?: string };

export function BuilderViewer({ project, path, version, active }: ViewerProps) {
  const [state, setState] = useState<State>();
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);
  const [view, setView] = useState<"report" | "edit" | "files" | "model">("report");
  const mode = view === "edit" ? "edit" : "view";
  const lastMode = useRef<"view" | "edit">("view");
  if (view === "report" || view === "edit") lastMode.current = mode;
  const [reload, setReload] = useState(0);
  const { rows: datasets } = useRows<DatasetRow>("dataset", undefined, { limit: 500 });

  const read = useCallback(() => get<State>(at(project, "report", path)).then((s) => (setState(s), s)), [project, path]);
  // Shown again in Power BI when the files changed (the server compares them: nothing is imported for nothing).
  const show = useCallback(async () => {
    setBusy(true);
    try {
      const out = await post<{ imported?: boolean; report: ReportRow }>(at(project, "report/preview", path), {});
      setError(undefined);
      await read();
      if (out.imported) setReload((n) => n + 1);
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  }, [project, path, read]);
  useEffect(() => {
    read().catch((e) => setError(errorText(e)));
    // Several files are often written one after the other: shown once they are.
    const t = setTimeout(() => void show(), 700);
    return () => clearTimeout(t);
  }, [version, read, show]);
  // Imported by the server after the assistant's change: drawn again.
  useEffect(() => onReportNote(path, (n) => (n.error ? setError(n.error) : (setError(undefined), void read().then(() => setReload((x) => x + 1), () => undefined)))), [path, read]);

  const r = state?.report;
  const ref = useMemo(() => embedRef(r), [r?.pbi_id, r?.workspace_id]); // eslint-disable-line react-hooks/exhaustive-deps
  const embed = useEmbed(ref, reload, lastMode.current);
  const report = useRef<Report>(undefined);
  report.current = embed.report;
  const ready = useRef(embed.ready);
  ready.current = embed.ready;
  useEffect(() => registerReport(project, path, { report: () => report.current, ready: () => ready.current() }), [project, path]);

  // A save in Power BI's editor: written back into the folder.
  useEffect(() => {
    const rep = embed.report;
    if (!rep || lastMode.current !== "edit") return;
    const saved = () =>
      tell(
        post<{ changed: number }>(at(project, "report/pull", path), {}).then((out) => {
          projectsChanged();
          toast.success(`Saved into the folder (${out.changed} file${out.changed === 1 ? "" : "s"}).`);
        }),
      );
    rep.on("saved", saved);
    return () => rep.off("saved", saved);
  }, [embed.report, project, path]);

  const problem = error ?? state?.error;
  const noModel = problem && /semantic model/i.test(problem);
  const dataset = state?.dataset && "id" in state.dataset ? state.dataset : undefined;
  return (
    <>
      <FileBar
        project={project}
        path={path}
        download={false}
        views={<Views value={view} onChange={setView} options={[{ id: "report", label: "Report" }, { id: "edit", label: "Edit" }, { id: "files", label: "Files" }, { id: "model", label: "Semantic model" }]} />}
      >
        {busy && <span className="flex items-center gap-1.5 text-[12px] text-muted-foreground"><Loader2Icon className="size-3.5 animate-spin" /> Showing in Power BI…</span>}
        <Button variant="ghost" size="icon-sm" disabled={busy} title="Show the folder again in Power BI" aria-label="Show the folder again" onClick={() => void show()}><RefreshCwIcon /></Button>
        <ExportButton project={project} path={path} format="pbix" label=".pbix" name={baseName(path)} />
      </FileBar>
      {state?.legacy && (
        <div className="flex items-center gap-3 border-b bg-muted/50 px-4 py-2 text-[12.5px]">
          <span className="flex-1">This report is in the old format (one report.json): the assistant changes the PBIR format, which Power BI Desktop opens as well.</span>
          <Button variant="outline" size="sm" onClick={() => tell(post(at(project, "report/convert", path), {}).then(() => (projectsChanged(), toast.success("Converted to PBIR."))))}><UploadIcon /> Convert</Button>
        </div>
      )}
      {problem && (
        <div className="flex flex-col gap-2 border-b p-3">
          <ErrorBox>{problem}</ErrorBox>
          {noModel && (
            <select className="input max-w-sm" value={r?.dataset_id ?? ""} onChange={(e) => tell(post(at(project, "report/model", path), { datasetId: Number(e.target.value) }).then(show))}>
              <option value="">Its published semantic model…</option>
              {(datasets ?? []).map((d) => <option key={d.id} value={d.id}>{d.name}</option>)}
            </select>
          )}
        </div>
      )}
      {view === "edit" && <div className="border-b bg-muted/50 px-4 py-1.5 text-[12.5px] text-muted-foreground">Power BI's editor: what you save there is written into the folder. A change of the files reloads the report: save before asking the assistant.</div>}
      <div className="relative flex min-h-0 flex-1 flex-col">
        {/* The report stays shown under the other views (they lie over it: a hidden Power BI report can come back blank). */}
        {ref ? <ReportFrame embed={embed} refOf={ref} active={active && (view === "report" || view === "edit")} /> : <Empty icon={problem ? undefined : <Loader2Icon className="animate-spin" />} title={problem ? "Not shown in Power BI" : "Showing the folder in Power BI…"}>{problem ? "Its files are in Files." : "Its files are imported into your My workspace (private) to be drawn here."}</Empty>}
        {view === "files" && <div className="absolute inset-0 z-20 bg-card"><FilesView load={() => get<FileContent[]>(at(project, "report/files", path))} version={version} /></div>}
        {view === "model" && <div className="absolute inset-0 z-20 bg-card"><ModelView datasetId={dataset?.id ?? r?.dataset_id} /></div>}
      </div>
    </>
  );
}
