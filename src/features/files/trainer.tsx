/**
 * A `-trainer.json` file: the library report it names, embedded with the page, slicers and filters it keeps. What the
 * user changes on the report is saved into the file; a change of the file (the assistant, another program) is put on
 * the report.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { ExternalLinkIcon } from "lucide-react";
import { toast } from "sonner";
import type { TrainerFile } from "@shared/files";
import { applyView, viewKey, viewToFile, type ReportView } from "@shared/trainer";
import { ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { useEmbed, type Report } from "@/features/powerbi/embed";
import { ModelView } from "@/features/views/model-view";
import { ReportFrame } from "@/features/views/report-view";
import { StructureView } from "@/features/views/structure-view";
import { errorText, get, put } from "@/lib/api";
import { embedRef, type ReportRow } from "@/lib/db";
import { at } from "@/lib/projects";
import { reportActions } from "@/tools/browser/report-actions";
import { FileBar, Views, type ViewerProps } from "./common";
import { registerReport } from "./reports";

export function TrainerViewer({ project, path, version, active }: ViewerProps) {
  const [data, setData] = useState<{ file: TrainerFile; report: ReportRow }>();
  const [error, setError] = useState<string>();
  const [view, setView] = useState<"report" | "structure" | "model">("report");
  useEffect(() => {
    let gone = false;
    get<{ file: TrainerFile; report: ReportRow }>(at(project, "trainer", path)).then((d) => !gone && (setData(d), setError(undefined)), (e) => !gone && setError(errorText(e)));
    return () => void (gone = true);
  }, [project, path, version]);
  const r = data?.report;
  const ref = useMemo(() => embedRef(r), [r?.pbi_id, r?.workspace_id, r?.app_id]); // eslint-disable-line react-hooks/exhaustive-deps
  const embed = useEmbed(ref);
  const report = useRef<Report>(undefined);
  report.current = embed.report;
  const ready = useRef(embed.ready);
  ready.current = embed.ready;
  const actions = useMemo(() => reportActions(() => report.current, () => ready.current()), []);
  useEffect(() => registerReport(project, path, { report: () => report.current, ready: () => ready.current() }), [project, path]);

  // `known`: the view on screen that is already in the file (or the report's own at its opening).
  const known = useRef<string>(undefined);
  const applying = useRef(false);
  const file = useRef<TrainerFile>(undefined);
  file.current = data?.file;
  const current = useCallback(async () => viewKey(viewToFile(file.current!, (await actions["report.view"]({})) as ReportView)), [actions]);

  // The file's view put on the report: when it has loaded, then each time the file changed elsewhere.
  const wanted = data && viewKey(data.file);
  useEffect(() => {
    if (!embed.report || !data || wanted === known.current) return;
    let gone = false;
    applying.current = true;
    void (async () => {
      await ready.current();
      const before = (await actions["report.view"]({})) as ReportView;
      if (gone) return;
      const has = !!(data.file.page || data.file.slicers?.length || data.file.filters?.length);
      if (has && viewKey(viewToFile(data.file, before)) !== wanted) {
        const failed = await applyView(actions, data.file, before);
        if (failed.length) toast.warning(`Not everything of the view could be shown: ${failed.slice(0, 3).join("; ")}`);
      }
      known.current = await current();
    })()
      .catch(() => undefined)
      .finally(() => !gone && (applying.current = false));
    return () => void (gone = true);
  }, [embed.report, wanted]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => void (known.current = undefined), [embed.report]);

  // The user's changes on the report, saved into the file a moment later.
  useEffect(() => {
    const rep = embed.report;
    if (!rep) return;
    let t: ReturnType<typeof setTimeout>;
    const save = async () => {
      if (applying.current || known.current === undefined || !file.current) return;
      const next = viewToFile(file.current, (await actions["report.view"]({})) as ReportView);
      const key = viewKey(next);
      if (applying.current || key === known.current) return;
      known.current = key;
      await put(at(project, "file", path), { text: `${JSON.stringify(next, null, 2)}\n`, quiet: true });
    };
    const later = () => (clearTimeout(t), (t = setTimeout(() => void save().catch(() => undefined), 900)));
    for (const e of ["rendered", "pageChanged", "filtersApplied"]) rep.on(e, later);
    return () => {
      clearTimeout(t);
      // Only these handlers: others follow the page too.
      for (const e of ["rendered", "pageChanged", "filtersApplied"]) rep.off(e, later);
    };
  }, [embed.report, project, path]); // eslint-disable-line react-hooks/exhaustive-deps

  return (
    <>
      <FileBar project={project} path={path} download={false} views={<Views value={view} onChange={setView} options={[{ id: "report", label: "Report" }, { id: "structure", label: "Structure" }, { id: "model", label: "Semantic model" }]} />}>
        {r?.url && <Button variant="ghost" size="sm" asChild><a href={r.url} target="_blank" rel="noreferrer"><ExternalLinkIcon /> Power BI</a></Button>}
      </FileBar>
      {error && <div className="p-4"><ErrorBox>{error}</ErrorBox></div>}
      <div className="relative flex min-h-0 flex-1 flex-col">
        {/* The report stays shown under the other views (they lie over it: a hidden Power BI report can come back blank). */}
        <ReportFrame embed={embed} refOf={ref} active={active && view === "report"} />
        {!data && !error && <div className="absolute inset-0"><Loading /></div>}
        {view !== "report" && r && <div className="absolute inset-0 z-20 bg-card">{view === "structure" ? <StructureView reportId={r.id} detail={r.detail} /> : <ModelView datasetId={r.dataset_id} />}</div>}
      </div>
    </>
  );
}
