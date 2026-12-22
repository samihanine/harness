/**
 * The project's folder: its files as a tree (a report's folder is one item), opened by a click; renamed, moved by
 * dragging, deleted, added (dropped from the computer), and the last changes taken back.
 */
import { useMemo, useRef, useState } from "react";
import { ChevronRightIcon, EllipsisIcon, FilePlusIcon, FolderOpenIcon, FolderPlusIcon, HistoryIcon, Loader2Icon, PencilIcon, SearchIcon, Trash2Icon, UndoIcon, UploadIcon, DownloadIcon, ExternalLinkIcon, MessageSquarePlusIcon } from "lucide-react";
import { toast } from "sonner";
import { fileName, folderOf, kindOf, type TreeEntry } from "@shared/files";
import { ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuSeparator, DropdownMenuTrigger } from "@/components/ui/dropdown-menu";
import { api, get, post } from "@/lib/api";
import { at, fileUrl, projectsChanged, type Project, type Tree } from "@/lib/projects";
import { cn } from "@/lib/utils";
import { KIND_ICONS, tell } from "./common";

export async function uploadFiles(project: number, files: Iterable<File>, folder = "") {
  const form = new FormData();
  for (const f of files) form.append("file", f, f.name);
  const { paths } = await api<{ paths: string[] }>(at(project, "upload", folder), { method: "POST", body: form });
  projectsChanged();
  return paths;
}

type Revision = { id: number; label: string; undone: number; created_at: string; files: string[]; conversation_id: string | null };
/** The last changes of the folder (the assistant's and the user's), each taken back by a click. */
function Changes({ project }: { project: number }) {
  const [list, setList] = useState<Revision[]>();
  const undo = (r: Revision) =>
    tell(
      post<{ restored: string[]; kept: string[] }>(at(project, "undo"), { revision: r.id }).then((u) => {
        projectsChanged();
        u.kept.length ? toast.warning(`Undone, but left as they are (changed since): ${u.kept.join(", ")}`) : toast.success(`Undone: ${r.label}`);
      }),
    );
  return (
    <DropdownMenu onOpenChange={(o) => o && void get<Revision[]>(at(project, "versions")).then(setList, () => setList([]))}>
      <DropdownMenuTrigger asChild><Button variant="ghost" size="icon-sm" title="Changes (undo)" aria-label="Changes"><HistoryIcon /></Button></DropdownMenuTrigger>
      <DropdownMenuContent align="end" className="max-h-[60vh] w-80 overflow-y-auto">
        {!list && <div className="p-3"><Loader2Icon className="size-4 animate-spin" /></div>}
        {list?.length === 0 && <div className="px-2 py-1.5 text-[13px] text-muted-foreground">No change yet.</div>}
        {list?.map((r) => (
          <DropdownMenuItem key={r.id} disabled={!!r.undone} onSelect={() => undo(r)} className="group items-start">
            <div className="min-w-0 flex-1">
              <div className={cn("truncate text-[13px]", r.undone && "line-through")}>{r.label}</div>
              <div className="truncate text-[11.5px] text-muted-foreground">{new Date(`${r.created_at.replace(" ", "T")}Z`).toLocaleString(undefined, { dateStyle: "short", timeStyle: "short" })} · {r.files.slice(0, 3).join(", ")}{r.files.length > 3 ? ` +${r.files.length - 3}` : ""}</div>
            </div>
            {!r.undone && <span className="flex items-center gap-1 text-[11.5px] opacity-0 group-focus:opacity-100"><UndoIcon className="size-3.5" /> Undo</span>}
          </DropdownMenuItem>
        ))}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

export function FileTree({ project, tree, active, onOpen, onNew, onMention, onGone, onMoved }: { project: Project; tree: Tree; active?: string; onOpen: (path: string) => void; onNew: (folder: string) => void; /** Names the file in the message being written. */ onMention: (path: string) => void; onGone: (path: string) => void; onMoved: (from: string, to: string) => void }) {
  const [open, setOpen] = useState<Set<string>>(new Set());
  const [search, setSearch] = useState("");
  const [over, setOver] = useState<string>();
  const input = useRef<HTMLInputElement>(null);
  const words = search.toLowerCase().split(/\s+/).filter(Boolean);
  const children = useMemo(() => {
    const by = new Map<string, TreeEntry[]>();
    for (const e of tree.entries) by.set(folderOf(e.path), [...(by.get(folderOf(e.path)) ?? []), e]);
    for (const l of by.values()) l.sort((a, b) => Number(!!b.dir && kindOf(b.path, true) === "folder") - Number(!!a.dir && kindOf(a.path, true) === "folder"));
    return by;
  }, [tree.entries]);
  const upload = (files: FileList | null, folder = "") => files?.length && tell(uploadFiles(project.id, files, folder).then((p) => p.length === 1 && onOpen(p[0])));
  const rename = (path: string) => {
    const name = prompt("New name (or path in the project)", path)?.trim();
    if (name && name !== path) move(path, name);
  };
  const move = (from: string, to: string) => tell(post<{ path: string }>(at(project.id, "move"), { from, to }).then((r) => (projectsChanged(), onMoved(from, r.path))));
  const remove = (path: string) => confirm(`Delete "${path}"? (It can be taken back from Changes.)`) && tell(api(at(project.id, "file", path), { method: "DELETE" }).then(() => (projectsChanged(), onGone(path))));
  const drop = (e: React.DragEvent, folder: string) => {
    e.preventDefault();
    e.stopPropagation();
    setOver(undefined);
    const from = e.dataTransfer.getData("text/x-project-file");
    if (from) {
      const to = folder ? `${folder}/${fileName(from)}` : fileName(from);
      if (to !== from && !`${folder}/`.startsWith(`${from}/`)) move(from, to);
    } else upload(e.dataTransfer.files, folder);
  };
  const line = (e: TreeEntry, depth: number, full = false): React.ReactNode => {
    const kind = kindOf(e.path, e.dir);
    const folder = kind === "folder" || kind === "layouts";
    const isOpen = open.has(e.path);
    return (
      <div key={e.path}>
        <div
          className={cn("group flex items-center rounded-lg pr-1 text-[13px] hover:bg-muted", active === e.path && "bg-muted font-medium", folder && over === e.path && "ring-1 ring-ring")}
          draggable
          onDragStart={(ev) => (ev.dataTransfer.setData("text/x-project-file", e.path), ev.stopPropagation())}
          onDragOver={folder ? (ev) => (ev.preventDefault(), ev.stopPropagation(), setOver(e.path)) : undefined}
          onDragLeave={folder ? () => setOver(undefined) : undefined}
          onDrop={folder ? (ev) => drop(ev, e.path) : undefined}
        >
          <button title={e.path} className="flex min-w-0 flex-1 items-center gap-1.5 py-1 text-left [&_svg]:size-4 [&_svg]:shrink-0" style={{ paddingLeft: 6 + depth * 14 }} onClick={() => (kind === "folder" ? setOpen((s) => (s.has(e.path) ? (s.delete(e.path), new Set(s)) : new Set(s).add(e.path))) : onOpen(e.path))}>
            {kind === "folder" ? <ChevronRightIcon className={cn("!size-3.5 text-muted-foreground transition-transform", isOpen && "rotate-90")} /> : <span className="w-3.5 shrink-0" />}
            {kind === "folder" && isOpen ? <FolderOpenIcon className="text-muted-foreground" /> : <span className="shrink-0 text-muted-foreground">{KIND_ICONS[kind]}</span>}
            <span className="truncate">{full ? e.path : fileName(e.path)}</span>
          </button>
          <DropdownMenu>
            <DropdownMenuTrigger asChild><button className="rounded p-0.5 text-muted-foreground opacity-0 group-hover:opacity-100 hover:text-foreground focus-visible:opacity-100 data-[state=open]:opacity-100" aria-label={`Actions on ${fileName(e.path)}`}><EllipsisIcon className="size-4" /></button></DropdownMenuTrigger>
            <DropdownMenuContent align="end">
              {kind === "folder" && <DropdownMenuItem onSelect={() => onNew(e.path)}><FilePlusIcon /> New document here</DropdownMenuItem>}
              <DropdownMenuItem onSelect={() => onMention(e.path)}><MessageSquarePlusIcon /> Mention in the chat</DropdownMenuItem>
              <DropdownMenuItem onSelect={() => tell(post(at(project.id, "open", e.path), {}))}><ExternalLinkIcon /> Open on the computer</DropdownMenuItem>
              {!e.dir && <DropdownMenuItem asChild><a href={fileUrl(project.id, e.path, { download: 1 })} download><DownloadIcon /> Download</a></DropdownMenuItem>}
              <DropdownMenuItem onSelect={() => rename(e.path)}><PencilIcon /> Rename or move</DropdownMenuItem>
              <DropdownMenuSeparator />
              <DropdownMenuItem variant="destructive" onSelect={() => remove(e.path)}><Trash2Icon /> Delete</DropdownMenuItem>
            </DropdownMenuContent>
          </DropdownMenu>
        </div>
        {!full && kind === "folder" && isOpen && ((children.get(e.path) ?? []).map((c) => line(c, depth + 1)))}
      </div>
    );
  };
  return (
    <div className="flex h-full min-h-0 flex-col" onDragOver={(e) => (e.preventDefault(), setOver(""))} onDragLeave={() => setOver(undefined)} onDrop={(e) => drop(e, "")}>
      <div className="flex h-12 shrink-0 items-center gap-0.5 border-b pr-1.5 pl-3">
        <button className="min-w-0 flex-1 truncate text-left text-[13px] font-semibold" title={`${project.path}\nOpen the folder`} onClick={() => tell(post(at(project.id, "open", "."), {}))}>{project.kind === "scratch" ? "Files" : project.name}</button>
        <Changes project={project.id} />
        <DropdownMenu>
          <DropdownMenuTrigger asChild><Button variant="ghost" size="icon-sm" title="Add" aria-label="Add"><FilePlusIcon /></Button></DropdownMenuTrigger>
          <DropdownMenuContent align="end">
            <DropdownMenuItem onSelect={() => onNew("")}><FilePlusIcon /> New document</DropdownMenuItem>
            <DropdownMenuItem onSelect={() => input.current?.click()}><UploadIcon /> Add files</DropdownMenuItem>
            <DropdownMenuItem onSelect={() => { const n = prompt("Folder name")?.trim(); if (n) tell(post(at(project.id, "folder", n), {}).then(projectsChanged)); }}><FolderPlusIcon /> New folder</DropdownMenuItem>
          </DropdownMenuContent>
        </DropdownMenu>
        <input ref={input} type="file" multiple hidden onChange={(e) => (upload(e.target.files), (e.target.value = ""))} />
      </div>
      {tree.entries.length > 12 && (
        <div className="m-2 mb-0 flex items-center gap-1.5 rounded-lg border px-2">
          <SearchIcon className="size-3.5 text-muted-foreground" />
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Find a file" className="h-7 min-w-0 flex-1 bg-transparent text-[12.5px] outline-none" />
        </div>
      )}
      <div className={cn("min-h-0 flex-1 overflow-auto p-1.5", over === "" && "rounded-lg ring-1 ring-ring/50 ring-inset")}>
        {tree.error && <ErrorBox>{tree.error}</ErrorBox>}
        {words.length ? tree.entries.filter((e) => words.every((w) => e.path.toLowerCase().includes(w))).slice(0, 200).map((e) => line(e, 0, true)) : (children.get("") ?? []).map((e) => line(e, 0))}
        {tree.loaded && !tree.error && !tree.entries.length && <div className="px-3 py-6 text-center text-[12.5px] text-muted-foreground">Empty folder. Drop files here, or ask the assistant.</div>}
        {tree.truncated && <div className="px-2 py-2 text-[11.5px] text-muted-foreground">Too many files: only the first ones are listed.</div>}
      </div>
    </div>
  );
}
