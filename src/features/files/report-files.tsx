/** The Files view of a report folder: the report folder's files as a tree, and the chosen one's content (JSON shown indented). */
import { useEffect, useMemo, useState } from "react";
import { FileIcon, FileJsonIcon, FolderIcon, Loader2Icon } from "lucide-react";
import type { FileContent } from "@shared/folders";
import { Empty, ErrorBox } from "@/components/common";
import { errorText } from "@/lib/api";
import { cn } from "@/lib/utils";

const pretty = (f: FileContent) => {
  if (f.text === undefined) return `(binary file, ${Math.round(((f.base64?.length ?? 0) * 3) / 4 / 1024)} KB)`;
  try {
    return JSON.stringify(JSON.parse(f.text), null, 2);
  } catch {
    return f.text;
  }
};

/** A short label for a page's or a visual's folder: its display name or title when the file says it. */
function labelOf(files: FileContent[], dir: string) {
  const own = files.find((f) => f.path === `${dir}/page.json` || f.path === `${dir}/visual.json`);
  if (!own?.text) return undefined;
  try {
    const j = JSON.parse(own.text);
    return j.displayName ?? j.visual?.visualType ?? (j.visualGroup ? `group ${j.visualGroup.displayName ?? ""}` : undefined);
  } catch {
    return undefined;
  }
}

export function FilesView({ load, version }: { load: () => Promise<FileContent[]>; version?: string }) {
  const [files, setFiles] = useState<FileContent[]>();
  const [error, setError] = useState<string>();
  const [open, setOpen] = useState<string>();
  useEffect(() => {
    let stop = false;
    load().then((f) => !stop && (setFiles(f), setError(undefined)), (e) => !stop && setError(errorText(e)));
    return () => void (stop = true);
  }, [version]); // eslint-disable-line react-hooks/exhaustive-deps

  const tree = useMemo(() => {
    const dirs = new Map<string, string[]>();
    for (const f of files ?? []) {
      const parts = f.path.split("/");
      for (let i = 0; i < parts.length; i++) {
        const parent = parts.slice(0, i).join("/");
        const me = parts.slice(0, i + 1).join("/");
        const list = dirs.get(parent) ?? [];
        if (!list.includes(me)) list.push(me);
        dirs.set(parent, list);
      }
    }
    return dirs;
  }, [files]);
  const [closed, setClosed] = useState<Set<string>>(new Set(["StaticResources"]));

  if (error) return <div className="p-4"><ErrorBox>{error}</ErrorBox></div>;
  if (!files) return <Empty icon={<Loader2Icon className="animate-spin" />} title="Reading the folder…" />;
  const selected = files.find((f) => f.path === open);
  const node = (path: string, depth: number): React.ReactNode => {
    const children = tree.get(path);
    const name = path.split("/").pop()!;
    const label = children ? labelOf(files, path) : undefined;
    return (
      <div key={path}>
        <button
          className={cn("flex w-full items-center gap-1.5 truncate rounded-lg px-2 py-0.5 text-left text-[12.5px] hover:bg-muted", open === path && "bg-muted font-medium")}
          style={{ paddingLeft: 8 + depth * 14 }}
          onClick={() => (children ? setClosed((s) => (s.has(path) ? (s.delete(path), new Set(s)) : new Set(s.add(path)))) : setOpen(path))}
        >
          {children ? <FolderIcon className="size-3.5 shrink-0 text-muted-foreground" /> : /\.json$|\.pbir$/.test(name) ? <FileJsonIcon className="size-3.5 shrink-0 text-muted-foreground" /> : <FileIcon className="size-3.5 shrink-0 text-muted-foreground" />}
          <span className="truncate">{name}</span>
          {label && <span className="truncate text-muted-foreground">· {label}</span>}
        </button>
        {children && !closed.has(path) && children.sort().map((c) => node(c, depth + 1))}
      </div>
    );
  };
  return (
    <div className="flex h-full min-h-0">
      <div className="w-64 shrink-0 overflow-auto border-r py-2">{(tree.get("") ?? []).sort().map((p) => node(p, 0))}</div>
      <div className="min-w-0 flex-1 overflow-auto">
        {selected ? (
          <>
            <div className="sticky top-0 border-b bg-background px-4 py-2 font-mono text-[12px] text-muted-foreground">{selected.path}</div>
            <pre className="whitespace-pre-wrap break-words px-4 py-3 font-mono text-[12px] leading-relaxed">{pretty(selected)}</pre>
          </>
        ) : (
          <Empty title={`${files.length} files`}>Choose a file to see it. The assistant reads and changes these files; you can also change them in Power BI Desktop or an editor (the preview follows).</Empty>
        )}
      </div>
    </div>
  );
}
