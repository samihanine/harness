/**
 * Next to the chat: the open files as tabs, each drawn by its viewer. Reports (a trainer's, a report folder's) stay
 * mounted under the shown tab once opened — loading one takes seconds, and the assistant acts on it there.
 */
import { useEffect, useRef, useState } from "react";
import { Maximize2Icon, Minimize2Icon, PanelRightCloseIcon, PlusIcon, XIcon } from "lucide-react";
import { fileName, kindOf, layoutFolder, type DocKind } from "@shared/files";
import type { FileTab, Viewer } from "@shared/tabs";
import { closeTab, openTab } from "@shared/tabs";
import { Button } from "@/components/ui/button";
import { AnalysisViewer } from "@/features/analysis/page";
import type { Tree } from "@/lib/projects";
import { cn } from "@/lib/utils";
import { CsvViewer, ExcelViewer, ImageViewer, MarkdownViewer, OfficeViewer, OtherViewer, PdfViewer, TextViewer } from "./basic";
import { BuilderViewer } from "./builder";
import { KIND_ICONS, type ViewerProps } from "./common";
import { LayoutsViewer, PresenterViewer } from "./presenter";
import { TrainerViewer } from "./trainer";

/** Only these name folders among the documents. */
const tabKind = (path: string): DocKind => kindOf(path, /-layout$/i.test(path));
const isReport = (path: string) => ["trainer", "builder"].includes(tabKind(path));

function Content({ tab, onSheet, ...p }: ViewerProps & { tab: FileTab; tree: Tree; onSheet: (s: string) => void }) {
  const { tree } = p;
  switch (tabKind(tab.path)) {
    case "trainer": return <TrainerViewer {...p} />;
    case "builder": return <BuilderViewer {...p} />;
    case "presenter": return <PresenterViewer {...p} layouts={layoutsVersion(tree, layoutFolder(tab.path))} />;
    case "layouts": return <LayoutsViewer {...p} version={layoutsVersion(tree, tab.path)} />;
    case "excel": return <ExcelViewer {...p} sheet={tab.sheet} onSheet={onSheet} />;
    case "csv": return <CsvViewer {...p} />;
    case "analysis": return <AnalysisViewer {...p} />;
    case "markdown": return <MarkdownViewer {...p} />;
    case "image": return <ImageViewer {...p} />;
    case "pdf": return <PdfViewer {...p} />;
    case "office": return <OfficeViewer {...p} />;
    case "json":
    case "text": return <TextViewer {...p} />;
    default: return <OtherViewer {...p} />;
  }
}
const layoutsVersion = (tree: Tree, folder: string) => tree.entries.filter((e) => e.path.startsWith(`${folder}/`)).map((e) => `${e.path}:${e.modified}`).join("|");

export function FilePanel({ project, tree, viewer, onChange, onAdd, onFold, full, onFull }: { project: number; tree: Tree; viewer: Viewer; onChange: (f: (v: Viewer) => Viewer) => void; onAdd: () => void; onFold: () => void; /** The files alone, on the whole screen. */ full: boolean; onFull: (full: boolean) => void }) {
  const active = viewer.tabs.some((t) => t.path === viewer.active) ? viewer.active : viewer.tabs.at(-1)?.path;
  // The shown tab in sight, among many.
  const strip = useRef<HTMLDivElement>(null);
  useEffect(() => void strip.current?.querySelector("[aria-selected=true]")?.parentElement?.scrollIntoView({ block: "nearest", inline: "nearest" }), [active]);
  // Reports shown once in this conversation: kept drawn.
  const [kept, setKept] = useState<string[]>([]);
  useEffect(() => void (active && isReport(active) && setKept((k) => (k.includes(active) ? k : [...k, active]))), [active]);
  const mounted = viewer.tabs.filter((t) => t.path === active || (isReport(t.path) && kept.includes(t.path)));
  return (
    <div className="flex h-full min-w-0 flex-col">
      <div className="flex h-12 shrink-0 items-center gap-1 border-b px-2">
        <div ref={strip} className="flex min-w-0 items-center gap-1 overflow-x-auto [scrollbar-width:none]" role="tablist">
          {viewer.tabs.map((t) => (
            <div key={t.path} className={cn("group flex h-8 max-w-52 shrink-0 items-center rounded-lg text-[13px] [&_svg]:size-4 [&_svg]:shrink-0", t.path === active ? "bg-muted font-medium" : "text-muted-foreground hover:bg-muted/60")} onAuxClick={(e) => e.button === 1 && onChange((v) => closeTab(v, t.path))}>
              <button role="tab" aria-selected={t.path === active} title={t.path} onClick={() => onChange((v) => ({ ...v, active: t.path }))} className="flex min-w-0 items-center gap-1.5 py-1 pl-2.5">
                {KIND_ICONS[tabKind(t.path)]}
                <span className="truncate">{fileName(t.path)}</span>
              </button>
              <button onClick={() => onChange((v) => closeTab(v, t.path))} aria-label={`Close ${fileName(t.path)}`} className={cn("mx-1 rounded p-0.5 hover:bg-border [&_svg]:!size-3.5", t.path !== active && "opacity-0 group-hover:opacity-100 focus-visible:opacity-100")}><XIcon /></button>
            </div>
          ))}
        </div>
        <Button variant="ghost" size="icon-sm" onClick={onAdd} title="Open a tab" aria-label="Open a tab"><PlusIcon /></Button>
        <Button variant="ghost" size="icon-sm" className="ml-auto" onClick={() => onFull(!full)} title={full ? "Leave full screen (Esc)" : "Full screen"} aria-label={full ? "Leave full screen" : "Full screen"}>{full ? <Minimize2Icon /> : <Maximize2Icon />}</Button>
        <Button variant="ghost" size="icon-sm" className={cn(full && "hidden")} onClick={onFold} title="Fold the files" aria-label="Fold the files"><PanelRightCloseIcon /></Button>
      </div>
      <div className="relative min-h-0 flex-1">
        {mounted.map((t) => (
          <div key={t.path} className={cn("absolute inset-0 flex flex-col bg-card", t.path === active ? "z-10" : "z-0")} aria-hidden={t.path !== active} inert={t.path !== active}>
            <Content tab={t} tree={tree} project={project} path={t.path} version={tree.versionOf(t.path)} active={t.path === active} onSheet={(sheet) => onChange((v) => openTab(v, { path: t.path, sheet }))} />
          </div>
        ))}
      </div>
    </div>
  );
}
