/** The viewers of ordinary files: text and code, markdown, CSV, Excel, pictures, PDF, Office files read as markdown. */
import { useEffect, useState } from "react";
import ReactMarkdown from "react-markdown";
import remarkGfm from "remark-gfm";
import { ExternalLinkIcon, FileIcon } from "lucide-react";
import { fileName } from "@shared/files";
import { Pager } from "@/components/pager";
import { Empty, ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { formatValue } from "@/features/analysis/format";
import { SheetGrid, type View } from "@/features/workbook/sheet-grid";
import { errorText, get, post } from "@/lib/api";
import { at, fileUrl } from "@/lib/projects";
import { cn } from "@/lib/utils";
import { FileBar, tell, Views, type ViewerProps } from "./common";
import { TextEditor, useText } from "./text";

/** A markdown file's text: its pictures are read next to it, in the project. */
export function MarkdownText({ text, project, path }: { text: string; project: number; path: string }) {
  const src = (s?: string) => {
    if (!s || /^(https?:|data:)/.test(s)) return s;
    const parts = s.startsWith("/") ? [] : path.split("/").slice(0, -1);
    for (const p of decodeURIComponent(s).split("/")) p === ".." ? parts.pop() : p && p !== "." && parts.push(p);
    return fileUrl(project, parts.join("/"));
  };
  return (
    <div className="markdown">
      <ReactMarkdown remarkPlugins={[remarkGfm]} components={{ img: ({ src: s, alt }) => <img src={src(typeof s === "string" ? s : undefined)} alt={alt ?? ""} className="max-w-full rounded-lg" />, a: ({ href, children }) => <a href={href} target="_blank" rel="noreferrer">{children}</a> }}>{text}</ReactMarkdown>
    </div>
  );
}

export function TextViewer({ project, path, version }: ViewerProps) {
  const file = useText(project, path, version);
  const html = /\.(html?|svg)$/i.test(path);
  const [view, setView] = useState<"page" | "source">(html ? "page" : "source");
  return (
    <>
      <FileBar project={project} path={path} views={html && <Views value={view} onChange={setView} options={[{ id: "page", label: "Page" }, { id: "source", label: "Source" }]} />} open={html ? "Open" : undefined} />
      {/* A page of the project runs apart: no access to the app nor to the network but for its libraries. */}
      {html && view === "page" ? <iframe key={version} title={fileName(path)} src={fileUrl(project, path, { v: version })} sandbox="allow-scripts" className="min-h-0 w-full flex-1 border-0 bg-white" /> : <TextEditor file={file} path={path} wrap={!/\.(csv|tsv|log)$/i.test(path)} />}
    </>
  );
}

export function MarkdownViewer({ project, path, version }: ViewerProps) {
  const file = useText(project, path, version);
  const [view, setView] = useState<"read" | "edit">("read");
  return (
    <>
      <FileBar project={project} path={path} views={<Views value={view} onChange={setView} options={[{ id: "read", label: "Read" }, { id: "edit", label: "Edit" }]} />} />
      {view === "edit" || file.error ? <TextEditor file={file} path={path} /> : file.text === undefined ? <Loading /> : (
        <div className="min-h-0 flex-1 overflow-auto"><div className="mx-auto max-w-3xl px-8 py-7 text-[14.5px]">{file.text.trim() ? <MarkdownText text={file.text} project={project} path={path} /> : <span className="text-muted-foreground">Empty note.</span>}</div></div>
      )}
    </>
  );
}

function CsvTable({ project, path, version }: ViewerProps) {
  const [data, setData] = useState<{ columns: string[]; rows: unknown[][]; at: number; total: number }>();
  const [from, setFrom] = useState(1);
  const [error, setError] = useState<string>();
  useEffect(() => void get<typeof data>(at(project, "table", path, { at: from - 1 })).then((d) => (setData(d), setError(undefined)), (e) => setError(errorText(e))), [project, path, version, from]);
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (!data) return <Loading />;
  const number = data.columns.map((_, i) => data.rows.some((r) => typeof r[i] === "number"));
  return (
    <>
    <div key={data.at} className="min-h-0 flex-1 overflow-auto">
      <table className="border-separate border-spacing-0 text-[12.5px]">
        <thead className="sticky top-0 z-10 bg-card"><tr><th className="border-b px-2" />{data.columns.map((c, i) => <th key={i} className={cn("border-b px-3 py-1.5 text-left font-semibold whitespace-nowrap", number[i] && "text-right")}>{c}</th>)}</tr></thead>
        <tbody>{data.rows.map((r, n) => <tr key={n} className="hover:bg-muted/40"><td className="border-b border-border/50 px-2 text-right text-[11px] text-muted-foreground tabular-nums">{data.at + n + 1}</td>{r.map((c, i) => <td key={i} className={cn("max-w-96 truncate border-b border-border/50 px-3 py-1 whitespace-nowrap", number[i] && "text-right tabular-nums")}>{typeof c === "number" ? formatValue(c) : String(c ?? "")}</td>)}</tr>)}</tbody>
      </table>
    </div>
    {data.total > 1000 && <div className="shrink-0 border-t px-2 py-0.5"><Pager what="rows" at={data.at + 1} size={1000} total={data.total} onChange={setFrom} /></div>}
    </>
  );
}

export function CsvViewer(p: ViewerProps) {
  const file = useText(p.project, p.path, p.version);
  const [view, setView] = useState<"table" | "text">("table");
  const empty = file.text !== undefined && !file.text.trim();
  return (
    <>
      <FileBar project={p.project} path={p.path} open="Open" views={<Views value={empty ? "text" : view} onChange={setView} options={[{ id: "table", label: "Table" }, { id: "text", label: "Edit" }]} />} />
      {view === "table" && !empty ? <CsvTable {...p} /> : <TextEditor file={file} path={p.path} wrap={false} />}
    </>
  );
}

export function ExcelViewer({ project, path, version, sheet, onSheet }: ViewerProps & { sheet?: string; onSheet: (s: string) => void }) {
  const [view, setView] = useState<View>();
  const sheets = view?.sheets ?? [];
  const shown = sheet && sheets.some((s) => s.name === sheet) ? sheet : undefined;
  return (
    <>
      <FileBar project={project} path={path} open="Open in Excel" views={<span className="px-1 text-[12px] text-muted-foreground">Read only here: ask the assistant, or change it in Excel</span>} />
      <SheetGrid project={project} path={path} sheet={sheet} version={version} onView={setView} />
      {sheets.length > 0 && (
        <div className="flex shrink-0 gap-0.5 overflow-x-auto border-t px-2 py-1">
          {sheets.map((s) => (
            <button key={s.name} onClick={() => onSheet(s.name)} className={cn("shrink-0 rounded-md border-b-2 px-2.5 py-1 text-[12.5px]", (shown ?? view?.name) === s.name ? "bg-muted font-medium" : "border-transparent text-muted-foreground hover:bg-muted/60", s.hidden && "italic opacity-60")} style={(shown ?? view?.name) === s.name ? { borderColor: s.color ?? "var(--foreground)" } : undefined}>{s.name}</button>
          ))}
        </div>
      )}
    </>
  );
}

export function ImageViewer({ project, path, version }: ViewerProps) {
  return (
    <>
      <FileBar project={project} path={path} />
      <div className="flex min-h-0 flex-1 items-center justify-center overflow-auto bg-muted/40 p-6"><img src={fileUrl(project, path, { v: version })} alt={fileName(path)} className="max-h-full max-w-full rounded-lg object-contain" /></div>
    </>
  );
}

export function PdfViewer({ project, path, version }: ViewerProps) {
  return (
    <>
      <FileBar project={project} path={path} open="Open" />
      <iframe title={fileName(path)} src={fileUrl(project, path, { v: version })} className="min-h-0 w-full flex-1 border-0" />
    </>
  );
}

export function OfficeViewer({ project, path, version }: ViewerProps) {
  const [text, setText] = useState<string>();
  const [error, setError] = useState<string>();
  useEffect(() => {
    let gone = false;
    fetch(`/api${at(project, "markdown", path)}`).then(async (r) => {
      const body = r.ok ? await r.text() : ((await r.json().catch(() => undefined))?.error ?? `Error ${r.status}`);
      if (!gone) r.ok ? (setText(body), setError(undefined)) : setError(body);
    }, (e) => !gone && setError(errorText(e)));
    return () => void (gone = true);
  }, [project, path, version]);
  return (
    <>
      <FileBar project={project} path={path} open="Open" views={<span className="px-1 text-[12px] text-muted-foreground">Its text, as the assistant reads it</span>} />
      {error ? <div className="p-5"><ErrorBox>{error}</ErrorBox></div> : text === undefined ? <Loading label="Reading the file…" /> : <div className="min-h-0 flex-1 overflow-auto"><div className="mx-auto max-w-3xl px-8 py-7 text-[14px]"><MarkdownText text={text} project={project} path={path} /></div></div>}
    </>
  );
}

export function OtherViewer({ project, path }: ViewerProps) {
  return (
    <>
      <FileBar project={project} path={path} />
      <Empty icon={<FileIcon />} title={fileName(path)}>
        This kind of file is not shown here.
        <div className="mt-3"><Button variant="outline" size="sm" onClick={() => tell(post(at(project, "open", path), {}))}><ExternalLinkIcon /> Open on the computer</Button></div>
      </Empty>
    </>
  );
}
