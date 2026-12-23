/**
 * A conversation on screen: the chat in the middle, alone while no file is open; the open files on the right, then the
 * folder's tree. A new conversation (or a project's page) is the same screen with nothing said yet.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Link, useNavigate } from "@tanstack/react-router";
import { DownloadIcon, EllipsisIcon, FolderIcon, FolderInputIcon, FolderTreeIcon, Loader2Icon, MessageSquareTextIcon, PanelRightOpenIcon, PencilIcon, Settings2Icon, ThumbsDownIcon, ThumbsUpIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import { closeTab, movedTabs, openTab } from "@shared/tabs";
import { Empty } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuSeparator, DropdownMenuTrigger } from "@/components/ui/dropdown-menu";
import { NewTabDialog } from "@/features/files/new-tab";
import { FilePanel } from "@/features/files/panel";
import { projectReportActions, reportNote } from "@/features/files/reports";
import { FileTree } from "@/features/files/tree";
import { Mascot, outfitOf } from "@/features/mascot";
import { ProjectSettings } from "@/features/projects/dialogs";
import { errorText, get, patch } from "@/lib/api";
import { deleteConversation, useChat, useConversations, type Chat } from "@/lib/chat";
import { at, projectsChanged, useProject, useProjects, useTree, type Project } from "@/lib/projects";
import { useSettings } from "@/lib/settings";
import { useLocal } from "@/lib/store";
import { cn } from "@/lib/utils";
import { Composer, type ComposerHandle } from "./composer";
import { Messages } from "./messages";

/** The conversation's name, feedback, project; asked from its "…" menu. */
function ConversationMenu({ chat }: { chat: Chat }) {
  const c = chat.conversation;
  const navigate = useNavigate();
  const projects = useProjects();
  const [dialog, setDialog] = useState<"comment" | "move">();
  const [text, setText] = useState("");
  if (!c || !chat.items.length) return null;
  const move = (p: Project) =>
    patch<{ copied: number; renamed: string[] }>(`/conversations/${c.id}`, { projectId: p.id }).then(
      (r) => {
        projectsChanged();
        setDialog(undefined);
        toast.success(`Moved to ${p.name}${r.copied ? ` with its ${r.copied} file${r.copied > 1 ? "s" : ""}` : ""}.`);
      },
      (e) => toast.error(errorText(e)),
    );
  return (
    <>
      <DropdownMenu>
        <DropdownMenuTrigger asChild>
          <Button variant="ghost" size="icon-sm" aria-label="This conversation">{c.rating === "up" ? <ThumbsUpIcon className="text-success" /> : c.rating === "down" ? <ThumbsDownIcon className="text-destructive" /> : <EllipsisIcon />}</Button>
        </DropdownMenuTrigger>
        <DropdownMenuContent align="end" className="w-60">
          <div className="px-2 py-1.5 text-[12px] text-muted-foreground">How was this conversation?</div>
          <div className="flex gap-1 px-2 pb-1.5">
            <Button variant={c.rating === "up" ? "dark" : "outline"} size="sm" className="flex-1" onClick={() => void chat.update({ rating: c.rating === "up" ? null : "up" })}><ThumbsUpIcon /> Good</Button>
            <Button variant={c.rating === "down" ? "dark" : "outline"} size="sm" className="flex-1" onClick={() => void chat.update({ rating: c.rating === "down" ? null : "down" })}><ThumbsDownIcon /> Bad</Button>
          </div>
          <DropdownMenuItem onSelect={() => (setText(c.comment ?? ""), setDialog("comment"))}><MessageSquareTextIcon /> {c.comment ? "Edit the comment" : "Add a comment"}</DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem onSelect={() => { const t = prompt("Name", c.title)?.trim(); if (t) void chat.update({ title: t }); }}><PencilIcon /> Rename</DropdownMenuItem>
          {c.project_kind === "scratch" && <DropdownMenuItem disabled={chat.running} onSelect={() => setDialog("move")}><FolderInputIcon /> Move to a project</DropdownMenuItem>}
          <DropdownMenuItem onSelect={() => void chat.exportJson()}><DownloadIcon /> Download (JSON)</DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem variant="destructive" onSelect={() => confirm(`Delete "${c.title}"?`) && void deleteConversation(c.id).then(() => navigate({ to: "/", search: {} }), (e) => toast.error(errorText(e)))}><Trash2Icon /> Delete</DropdownMenuItem>
        </DropdownMenuContent>
      </DropdownMenu>
      <Dialog open={!!dialog} onOpenChange={(o) => !o && setDialog(undefined)}>
        <DialogContent className="max-w-md rounded-3xl">
          <DialogHeader><DialogTitle>{dialog === "move" ? "Move to a project" : "Comment on this conversation"}</DialogTitle></DialogHeader>
          {dialog === "move" ? (
            <div className="flex max-h-80 flex-col gap-1 overflow-y-auto">
              <div className="mb-1 text-[13px] text-muted-foreground">Its files are copied into the project's folder.</div>
              {projects?.map((p) => <button key={p.id} onClick={() => void move(p)} className="flex items-center gap-2 rounded-xl px-3 py-2 text-left text-[14px] hover:bg-muted"><FolderIcon className="size-4 text-muted-foreground" /> <span className="truncate">{p.name}</span></button>)}
              {projects?.length === 0 && <div className="text-[13px]">No project yet: make one from the sidebar.</div>}
            </div>
          ) : (
            <>
              <textarea autoFocus value={text} onChange={(e) => setText(e.target.value)} rows={5} placeholder="What went well, what went wrong…" className="input h-auto py-2" />
              <Button variant="dark" onClick={() => void chat.update({ comment: text.trim() || null }).then(() => setDialog(undefined), (e) => toast.error(errorText(e)))}>Save</Button>
            </>
          )}
        </DialogContent>
      </Dialog>
    </>
  );
}

const IDEAS = ["Show me a report and tell me what stands out", "Build an analysis from a semantic model", "Look at the files here and summarize them", "Make a presentation of my results"];

/** A project's conversations, under its composer. */
function ProjectChats({ project }: { project: number }) {
  const list = useConversations(project);
  const navigate = useNavigate();
  if (!list?.length) return null;
  return (
    <div className="flex w-full flex-col">
      <div className="px-3 pb-1 text-[12.5px] font-medium text-muted-foreground">Conversations of this project</div>
      {list.map((c) => (
        <button key={c.id} onClick={() => void navigate({ to: "/", search: { c: c.id } })} className="flex items-center gap-3 rounded-xl border-b border-transparent px-3 py-2.5 text-left hover:bg-muted">
          <span className="min-w-0 flex-1 truncate text-[14px]">{c.title}</span>
          <span className="shrink-0 text-[12px] text-muted-foreground">{new Date(`${c.updated_at.replace(" ", "T")}Z`).toLocaleDateString(undefined, { day: "numeric", month: "short" })}</span>
        </button>
      ))}
    </div>
  );
}

/** Keeps to the end while it is written or drawn again narrower, unless the user went up to read. */
function useFollow(dep: unknown) {
  const el = useRef<HTMLDivElement>(null);
  const stuck = useRef(true);
  const at = useRef(0);
  const down = () => void (el.current && stuck.current && (el.current.scrollTop = el.current.scrollHeight));
  useEffect(down, [dep]);
  const ref = useCallback((node: HTMLDivElement | null) => {
    el.current = node;
    if (!node) return;
    const size = new ResizeObserver(down);
    size.observe(node);
    if (node.firstElementChild) size.observe(node.firstElementChild);
    return () => (size.disconnect(), void (el.current = null));
  }, []);
  const onScroll = (e: React.UIEvent<HTMLDivElement>) => {
    const { scrollTop, scrollHeight, clientHeight } = e.currentTarget;
    if (scrollHeight - scrollTop - clientHeight < 80) stuck.current = true;
    else if (scrollTop < at.current) stuck.current = false;
    at.current = scrollTop;
  };
  return { ref, onScroll };
}

export function Conversation({ id, projectId, fresh }: { id: string; projectId?: number; fresh: boolean }) {
  const navigate = useNavigate();
  const settings = useSettings();
  const pid = useRef<number>(undefined);
  const chatRef = useRef<Chat>(undefined);
  const [folded, setFolded] = useLocal("files-folded", false);
  const [treeOpen, setTreeOpen] = useLocal<boolean | null>("tree-open", null);
  const [width, setWidth] = useLocal<number | null>("chat-width", null);
  const [adding, setAdding] = useState<{ folder: string; start: "choice" | "kind" }>();
  const [editing, setEditing] = useState(false);
  const [signedIn, setSignedIn] = useState<boolean>();
  useEffect(() => void (fresh && get<{ signedIn: boolean }>("/auth").then((s) => setSignedIn(s.signedIn), () => undefined)), [fresh]);
  const composer = useRef<ComposerHandle>(null);
  const actions = useMemo(() => projectReportActions(() => pid.current, (path) => (chatRef.current?.setViewer((v) => openTab(v, { path })), setFolded(false))), []); // eslint-disable-line react-hooks/exhaustive-deps
  const chat = useChat({
    id,
    projectId,
    fresh,
    actions: () => actions,
    onSaved: (c) => void navigate({ to: "/", search: { c }, replace: true }),
    onEffect: (name, data) => {
      if (name === "tab") setFolded(false);
      if (name === "reload") reportNote(data as { path: string });
      if (name === "report_error") reportNote(data as { path: string; error: string });
    },
  });
  chatRef.current = chat;
  pid.current = chat.conversation?.project_id ?? projectId;
  const { project, error } = useProject(pid.current);
  const tree = useTree(project?.missing ? undefined : pid.current);
  const { tabs } = chat.viewer;
  const showPanel = tabs.length > 0 && !folded;
  const showTree = !!project && (treeOpen ?? tabs.length > 0);
  const own = project?.kind === "project";

  const open = useCallback(
    (path: string) => {
      setFolded(false);
      chat.setViewer((v) => openTab(v, { path }));
      // A file opened before anything is said: the conversation is kept with its tabs.
      if (!chat.conversation) void chat.ensure().then(() => chat.setViewer((v) => ({ ...v }))).catch((e) => toast.error(errorText(e)));
    },
    [chat.id, chat.conversation, chat.setViewer, chat.ensure], // eslint-disable-line react-hooks/exhaustive-deps
  );
  // A tab whose file is no longer in the tree: closed when it is gone, kept under its own path when it is there (just
  // made: the tree follows; given another way, as an absolute path).
  useEffect(() => {
    if (!project || !tree.loaded || tree.error) return;
    const known = new Set(tree.entries.map((e) => e.path));
    const lost = tabs.filter((t) => !known.has(t.path));
    if (!lost.length) return;
    const t = setTimeout(() => {
      for (const { path } of lost)
        void get<{ path: string | null }>(at(project.id, "where", path)).then((w) => {
          if (w.path === null) chat.setViewer((v) => closeTab(v, path));
          else if (w.path !== path) chat.setViewer((v) => movedTabs(v, path, w.path!));
        }, () => undefined);
    }, 800);
    return () => clearTimeout(t);
  }, [project?.id, tree.entries, tree.loaded, tree.error, tabs, chat.setViewer]); // eslint-disable-line react-hooks/exhaustive-deps

  // Full screen: the files over the whole app, and the browser's own full screen when it allows it. Esc leaves both.
  const [full, setFull] = useState(false);
  const goFull = useCallback((on: boolean) => {
    setFull(on);
    if (on) void document.documentElement.requestFullscreen?.().catch(() => undefined);
    else if (document.fullscreenElement) void document.exitFullscreen().catch(() => undefined);
  }, []);
  useEffect(() => {
    if (!full) return;
    const left = () => !document.fullscreenElement && setFull(false);
    const key = (e: KeyboardEvent) => e.key === "Escape" && !e.defaultPrevented && !document.querySelector("[role=dialog]") && goFull(false);
    document.addEventListener("fullscreenchange", left);
    window.addEventListener("keydown", key);
    return () => (document.removeEventListener("fullscreenchange", left), window.removeEventListener("keydown", key));
  }, [full, goFull]);
  useEffect(() => void (full && !showPanel && goFull(false)), [full, showPanel, goFull]);
  const lastItem = chat.items.at(-1);
  const follow = useFollow(`${chat.items.length}:${lastItem?.kind === "assistant" ? `${lastItem.text.length}:${lastItem.tools.length}` : ""}:${chat.status}:${!!chat.approval}:${chat.running}`);

  // The chat's width, dragged by its edge while files are open.
  const column = useRef<HTMLDivElement>(null);
  const drag = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    const handle = e.currentTarget;
    handle.setPointerCapture(e.pointerId);
    const start = e.clientX;
    const from = column.current?.getBoundingClientRect().width ?? 420;
    const at = (x: number) => Math.round(Math.min(window.innerWidth * 0.6, Math.max(320, from + x - start)));
    handle.onpointermove = (ev) => void (column.current && (column.current.style.width = `${at(ev.clientX)}px`));
    handle.onpointerup = (ev) => {
      handle.onpointermove = handle.onpointerup = null;
      setWidth(at(ev.clientX));
    };
  };

  if (chat.missing) return <Empty title="This conversation is no longer there"><Button variant="outline" size="sm" onClick={() => void navigate({ to: "/", search: {} })}>New chat</Button></Empty>;
  const empty = !chat.items.length;
  const loading = empty && !fresh && !chat.conversation;
  const write = <Composer chat={chat} entries={tree.entries} handle={composer} placeholder={own && empty ? `New chat in ${project.name}` : undefined} />;
  return (
    <div className="relative flex h-full min-w-0">
      <div
        ref={column}
        className={cn("flex min-w-0 flex-col", showPanel ? "w-full lg:w-[min(440px,40vw)] lg:shrink-0" : "flex-1")}
        style={showPanel && width && window.innerWidth >= 1024 ? { width } : showPanel ? undefined : { width: "auto" }}
        onDragOver={(e) => e.dataTransfer.types.includes("Files") && e.preventDefault()}
        onDrop={(e) => e.dataTransfer.files.length && (e.preventDefault(), composer.current?.add([...e.dataTransfer.files]))}
      >
        <header className="flex h-12 shrink-0 items-center gap-1 px-3">
          <div className="flex min-w-0 flex-1 items-center gap-1.5 text-[13.5px]">
            {own && <button className="flex min-w-0 shrink items-center gap-1.5 rounded-lg px-1.5 py-1 text-muted-foreground hover:bg-muted hover:text-foreground" title={project.path} onClick={() => void navigate({ to: "/", search: { p: project.id } })}><FolderIcon className="size-4 shrink-0" /> <span className="truncate">{project.name}</span></button>}
            {!empty && own && <span className="text-muted-foreground">/</span>}
            {!empty && <span className="min-w-0 truncate px-1 font-medium">{chat.conversation?.title}</span>}
          </div>
          <ConversationMenu chat={chat} />
          {project && <Button variant="ghost" size="icon-sm" title={own ? "Project settings" : "Settings of this folder"} aria-label="Project settings" onClick={() => setEditing(true)}><Settings2Icon /></Button>}
          {folded && tabs.length > 0 && <Button variant="ghost" size="sm" onClick={() => setFolded(false)}><PanelRightOpenIcon /> {tabs.length} open</Button>}
          <Button variant="ghost" size="icon-sm" aria-pressed={showTree} disabled={!project} title={project ? "The folder's files" : "The conversation has no file yet"} aria-label="Files" className={cn(showTree && "bg-muted")} onClick={() => setTreeOpen(!showTree)}><FolderTreeIcon /></Button>
        </header>
        {(error || project?.missing) && <div className="mx-4 mb-2 rounded-xl border border-destructive/30 bg-destructive/5 px-3 py-2 text-[13px] text-destructive">{error ?? `The folder is no longer there: ${project!.path}`}</div>}
        {loading ? (
          <div className="flex flex-1 items-center justify-center"><Loader2Icon className="size-5 animate-spin text-muted-foreground" /></div>
        ) : empty ? (
          <div className="min-h-0 flex-1 overflow-y-auto">
            <div className={cn("mx-auto flex min-h-full w-full max-w-3xl flex-col items-center gap-6 px-5 py-8", own ? "pt-[10vh]" : "justify-center pb-[14vh]")}>
              {!own && settings?.general.mascot !== false && <Mascot outfit={outfitOf("chat")} state="idle" size={96} />}
              <h1 className="text-center text-[26px] font-medium tracking-tight">{own ? project.name : "What are we working on?"}</h1>
              {own && project.instructions && <p className="line-clamp-2 max-w-xl text-center text-[13px] text-muted-foreground">{project.instructions}</p>}
              {signedIn === false && <Link to="/settings" search={{ tab: "powerbi" }} className="rounded-xl border border-primary/50 bg-primary/5 px-4 py-2 text-[13.5px] hover:bg-primary/10">Sign in to Microsoft first: Settings › Power BI</Link>}
              <div className="w-full">{write}</div>
              {own ? <ProjectChats project={project.id} /> : <div className="flex flex-wrap justify-center gap-2">{IDEAS.map((s) => <button key={s} onClick={() => composer.current?.insert(s)} className="rounded-full border px-3.5 py-1.5 text-[13px] text-muted-foreground hover:bg-muted hover:text-foreground">{s}</button>)}</div>}
            </div>
          </div>
        ) : (
          <>
            <div ref={follow.ref} onScroll={follow.onScroll} className="min-h-0 flex-1 overflow-y-auto">
              <div className="mx-auto w-full max-w-3xl px-5 pt-4 pb-10"><Messages chat={chat} onOpen={open} /></div>
            </div>
            <div className="mx-auto w-full max-w-3xl px-4 pb-4">{write}</div>
          </>
        )}
      </div>
      {tabs.length > 0 && project && (
        <>
          {showPanel && <div onPointerDown={drag} onDoubleClick={() => setWidth(null)} title="Drag to resize (double-click: default width)" className="hidden w-1.5 shrink-0 cursor-col-resize border-r hover:bg-border lg:block" />}
          {/* Folded, the files stay drawn out of sight: an embedded report takes seconds to load again. */}
          <div className={cn("bg-card", showPanel && full ? "fixed inset-0 z-40" : showPanel ? "absolute inset-0 z-20 lg:relative lg:z-0 lg:min-w-0 lg:flex-1" : "pointer-events-none invisible absolute inset-y-0 right-0 -z-10 w-[55%]")} inert={!showPanel}>
            <FilePanel project={project.id} tree={tree} viewer={chat.viewer} onChange={chat.setViewer} onAdd={() => setAdding({ folder: "", start: "choice" })} onFold={() => setFolded(true)} full={full} onFull={goFull} />
          </div>
        </>
      )}
      {showTree && project && (
        <div className="absolute inset-y-0 right-0 z-10 w-60 shrink-0 border-l bg-card max-lg:hidden lg:relative">
          <FileTree
            project={project}
            tree={tree}
            active={showPanel ? chat.viewer.active : undefined}
            onOpen={open}
            onNew={(folder) => setAdding({ folder, start: "kind" })}
            onMention={(path) => composer.current?.insert(/\s/.test(path) ? `"${path}"` : path)}
            onGone={(path) => chat.setViewer((v) => v.tabs.filter((t) => t.path === path || t.path.startsWith(`${path}/`)).reduce((x, t) => closeTab(x, t.path), v))}
            onMoved={(from, to) => chat.setViewer((v) => movedTabs(v, from, to))}
          />
        </div>
      )}
      <NewTabDialog open={!!adding} onOpenChange={(o) => !o && setAdding(undefined)} folder={adding?.folder} start={adding?.start} ensure={chat.ensure} tree={tree} onOpen={open} />
      {editing && project && <ProjectSettings project={project} onOpenChange={setEditing} onDeleted={() => void navigate({ to: "/", search: {} })} />}
    </div>
  );
}
