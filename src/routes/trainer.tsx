/** Trainer: a report of the library embedded, and an assistant that reads it, sets its slicers and filters, and explains. */
import { useMemo, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { BarChart3Icon, DatabaseIcon, ExternalLinkIcon, FileJsonIcon, GraduationCapIcon } from "lucide-react";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker, useElement } from "@/components/pickers";
import { Empty, ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { ReportFrame } from "@/features/views/report-view";
import { ModelView } from "@/features/views/model-view";
import { StructureView } from "@/features/views/structure-view";
import { captureView, showView, useEmbed, type Report } from "@/features/powerbi/embed";
import { reportActions } from "@/tools/browser/report-actions";
import { useChat } from "@/lib/chat";
import { embedRef, type ReportRow } from "@/lib/db";
import { screenSearch } from "@/lib/params";

export const Route = createFileRoute("/trainer")({ component: Trainer, validateSearch: screenSearch });

type TabId = "report" | "structure" | "model";

function Trainer() {
  const { rows, current, select, loading, error } = useElement<ReportRow>("trainer", "report", { kind: "library" });
  const [tab, setTab] = useState<TabId>("report");
  const ref = useMemo(() => embedRef(current), [current?.pbi_id, current?.workspace_id, current?.app_id]); // eslint-disable-line react-hooks/exhaustive-deps
  const embed = useEmbed(ref);
  const reportRef = useRef<Report | undefined>(undefined);
  reportRef.current = embed.report;
  const chat = useChat({
    screen: "trainer",
    item: current ? { kind: "report", id: current.id } : undefined,
    actions: () => reportActions(() => reportRef.current, embed.ready),
    view: () => captureView(reportRef.current),
    restoreView: (state) => showView(() => reportRef.current, ref!.id, embed.ready, state),
  });
  return (
    <Workspace
      screen="trainer"
      title="Trainer"
      item={<RowPicker rows={rows} current={current} onSelect={select} empty="Choose a report" library="report" />}
      actions={current?.url && (
        <Button variant="outline" size="sm" asChild>
          <a href={current.url} target="_blank" rel="noreferrer"><ExternalLinkIcon /> Power BI</a>
        </Button>
      )}
      tabs={[{ id: "report", label: "Report", icon: <BarChart3Icon /> }, { id: "structure", label: "Structure", icon: <FileJsonIcon /> }, { id: "model", label: "Semantic model", icon: <DatabaseIcon /> }]}
      tab={tab}
      onTab={setTab}
      scroll={false}
      chat={<ChatPanel chat={chat} screen="trainer" itemLabel={(id) => rows.find((r) => String(r.id) === id)?.name} disabled={current ? undefined : "Choose a report first"} placeholder="Ask about the report, or what to show…" suggestions={["Explain this page", "Show me the figures for my biggest region", "What changed most compared to last year?"]} />}
    >
      {error ? (
        <div className="p-6"><ErrorBox>{error}</ErrorBox></div>
      ) : loading ? (
        <Loading label="Reading the library…" />
      ) : !current ? (
        <Empty icon={<GraduationCapIcon />} title="Choose a report">Pick a report of the library (or add one by its link there): the assistant reads it, filters it and explains it with you.</Empty>
      ) : (
        <div className="relative flex min-h-0 flex-1 flex-col">
          {/* The report stays loaded and shown under the other tabs (they lie over it, never hiding it: a hidden Power
              BI report can come back blank); the assistant keeps acting on it. */}
          <ReportFrame embed={embed} refOf={ref} active={tab === "report"} />
          {tab === "structure" && <div className="absolute inset-0 z-20 flex flex-col bg-card"><div className="min-h-0 flex-1"><StructureView reportId={current.id} detail={current.detail} /></div></div>}
          {tab === "model" && <div className="absolute inset-0 z-20 flex flex-col bg-card"><div className="min-h-0 flex-1"><ModelView datasetId={current.dataset_id} /></div></div>}
        </div>
      )}
    </Workspace>
  );
}
