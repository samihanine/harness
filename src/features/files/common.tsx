/** What the viewers share: their props, the bar over a file (its views on the left, its actions on the right), icons. */
import { useState, type ReactNode } from "react";
import { BarChart3Icon, BlocksIcon, DownloadIcon, ExternalLinkIcon, FileIcon, FileJsonIcon, FileTextIcon, FlaskConicalIcon, FolderIcon, ImageIcon, LayoutTemplateIcon, Loader2Icon, PresentationIcon, SheetIcon, TableIcon } from "lucide-react";
import { toast } from "sonner";
import type { DocKind, NewKind } from "@shared/files";
import { Button } from "@/components/ui/button";
import { errorText, post } from "@/lib/api";
import { at, fileUrl } from "@/lib/projects";
import { cn } from "@/lib/utils";

/** `version` changes when the file does; `active`: the tab shown (an embedded report stays drawn under the others). */
export type ViewerProps = { project: number; path: string; version?: string; active: boolean };

export const KIND_ICONS: Record<DocKind, ReactNode> = {
  trainer: <BarChart3Icon className="text-[#d28e05]" />,
  builder: <BlocksIcon className="text-[#d28e05]" />,
  presenter: <PresentationIcon className="text-[#e76624]" />,
  layouts: <LayoutTemplateIcon className="text-[#e76624]" />,
  excel: <SheetIcon className="text-[#0a8f4f]" />,
  csv: <TableIcon className="text-[#0a8f4f]" />,
  analysis: <FlaskConicalIcon className="text-[#6a4ce2]" />,
  markdown: <FileTextIcon />,
  json: <FileJsonIcon />,
  image: <ImageIcon />,
  pdf: <FileTextIcon className="text-[#d33f3f]" />,
  office: <FileTextIcon className="text-[#257de0]" />,
  text: <FileTextIcon />,
  file: <FileIcon />,
  folder: <FolderIcon />,
};
/** The documents of the "New" dialog, in words. */
export const NEW_INFO: Record<NewKind, { label: string; about: string }> = {
  trainer: { label: "Report view", about: "A report of the Library with its page, slicers and filters" },
  builder: { label: "Report to build", about: "A Power BI report folder, changed page by page" },
  analysis: { label: "Analysis", about: "A page of live tables, charts and key figures" },
  presenter: { label: "Presentation", about: "Slides in markdown, drawn with layouts" },
  excel: { label: "Excel workbook", about: "An empty .xlsx" },
  csv: { label: "CSV", about: "A table as text" },
  markdown: { label: "Note", about: "A markdown text" },
};

export const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

/** The views of a file (Report / Structure…) as small pills. */
export function Views<T extends string>({ value, onChange, options }: { value: T; onChange: (v: T) => void; options: { id: T; label: string }[] }) {
  return (
    <div className="flex items-center gap-0.5 rounded-full bg-muted p-0.5" role="tablist">
      {options.map((o) => (
        <button key={o.id} role="tab" aria-selected={value === o.id} onClick={() => onChange(o.id)} className={cn("h-7 rounded-full px-3 text-[12.5px] whitespace-nowrap", value === o.id ? "bg-card font-medium shadow-xs" : "text-muted-foreground hover:text-foreground")}>
          {o.label}
        </button>
      ))}
    </div>
  );
}

/** The bar over a file; `download` false: no download of the file itself. */
export function FileBar({ project, path, views, children, open, download = true }: { project: number; path: string; views?: ReactNode; children?: ReactNode; /** "Open in Excel", "Open"…: with the computer's own program. */ open?: string; download?: boolean }) {
  return (
    <div className="flex min-h-11 shrink-0 flex-wrap items-center gap-1.5 border-b px-3 py-1.5">
      {views}
      <div className="flex-1" />
      {children}
      {open && <Button variant="ghost" size="sm" onClick={() => tell(post(at(project, "open", path), {}))}><ExternalLinkIcon /> {open}</Button>}
      {download && <Button variant="ghost" size="icon-sm" title="Download" aria-label="Download" asChild><a href={fileUrl(project, path, { download: 1 })} download><DownloadIcon /></a></Button>}
    </div>
  );
}

/** A download the server prepares (a PowerPoint, an Excel file, a .pbix): it takes a moment, and may fail with a reason. */
export function ExportButton({ project, path, format, label, name, views, title }: { project: number; path: string; format: string; label: string; name: string; /** A presentation's Power BI views. */ views?: "live" | "pictures"; title?: string }) {
  const [busy, setBusy] = useState(false);
  const run = async () => {
    setBusy(true);
    try {
      const r = await fetch(`/api${at(project, "export", path, { format, ...(views && { views }) })}`);
      if (!r.ok) throw new Error((await r.json().catch(() => undefined))?.error ?? `Error ${r.status}`);
      const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(await r.blob()), download: `${name}.${format}` });
      a.click();
      const said = r.headers.get("x-warnings");
      if (said) toast.warning(decodeURIComponent(said), { duration: 15_000 });
      setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  return <Button variant="outline" size="sm" title={title} disabled={busy} onClick={() => void run()}>{busy ? <Loader2Icon className="animate-spin" /> : <DownloadIcon />} {label}</Button>;
}
