/**
 * The sidebar: a new chat, the search, the projects (the open one's conversations under it) and the other conversations
 * by date; the Library and the Settings below. Folded, only its buttons remain.
 */
import { useEffect, useState, type ReactNode } from "react";
import { Link, useLocation, useNavigate, useSearch } from "@tanstack/react-router";
import { ChevronRightIcon, EllipsisIcon, FolderIcon, FolderOpenIcon, FolderPlusIcon, LibraryIcon, Loader2Icon, MessagesSquareIcon, PanelLeftCloseIcon, PanelLeftOpenIcon, PencilIcon, PinIcon, PinOffIcon, SearchIcon, Settings2Icon, SettingsIcon, SquarePenIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogTitle } from "@/components/ui/dialog";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuSeparator, DropdownMenuTrigger } from "@/components/ui/dropdown-menu";
import type { LinkedChat } from "@shared/messenger";
import type { MainSearch } from "@/lib/address";
import { errorText, get, patch } from "@/lib/api";
import { deleteConversation, isRunning, isWaiting, useChatVersion, useConversations, type ConversationRow } from "@/lib/chat";
import { projectsChanged, useProjects, type Project } from "@/lib/projects";
import { useLocal } from "@/lib/store";
import { useLinkedChats } from "@/lib/teams";
import { cn } from "@/lib/utils";
import { NewProjectDialog, ProjectSettings } from "./dialogs";

const tell = (p: Promise<unknown>) => void p.then(projectsChanged, (e) => toast.error(errorText(e)));
const time = (s: string) => new Date(`${s.replace(" ", "T")}${s.includes("Z") ? "" : "Z"}`);

function Row({ active, icon, children, menu, onClick, title, nested }: { active?: boolean; icon?: ReactNode; children: ReactNode; menu?: ReactNode; onClick: () => void; title?: string; nested?: boolean }) {
  return (
    <div className={cn("group flex h-8.5 items-center rounded-xl pr-1 text-[13.5px] hover:bg-muted", active && "bg-muted font-medium")}>
      <button onClick={onClick} title={title} aria-current={active ? "page" : undefined} className={cn("flex h-full min-w-0 flex-1 items-center gap-2.5 pl-2.5 text-left [&_svg]:size-4.5 [&_svg]:shrink-0", nested && "pl-9.5")}>{icon}{children}</button>
      {menu}
    </div>
  );
}
const More = ({ label, children }: { label: string; children: ReactNode }) => (
  <DropdownMenu>
    <DropdownMenuTrigger asChild><button aria-label={label} className="rounded-md p-1 text-muted-foreground opacity-0 group-hover:opacity-100 hover:text-foreground focus-visible:opacity-100 data-[state=open]:opacity-100"><EllipsisIcon className="size-4" /></button></DropdownMenuTrigger>
    <DropdownMenuContent align="start">{children}</DropdownMenuContent>
  </DropdownMenu>
);

function ChatRow({ c, active, nested, onOpen, onGone }: { c: ConversationRow; active: boolean; nested?: boolean; onOpen: () => void; onGone: () => void }) {
  return (
    <Row
      active={active}
      nested={nested}
      onClick={onOpen}
      title={c.title}
      menu={
        <More label={`Actions on ${c.title}`}>
          <DropdownMenuItem onSelect={() => { const t = prompt("Name", c.title)?.trim(); if (t) tell(patch(`/conversations/${c.id}`, { title: t })); }}><PencilIcon /> Rename</DropdownMenuItem>
          <DropdownMenuItem onSelect={() => tell(patch(`/conversations/${c.id}`, { pinned: !c.pinned }))}>{c.pinned ? <PinOffIcon /> : <PinIcon />} {c.pinned ? "Unpin" : "Pin"}</DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem variant="destructive" onSelect={() => confirm(`Delete "${c.title}"${c.project_kind === "scratch" ? " and its files" : ""}?`) && tell(deleteConversation(c.id).then(onGone))}><Trash2Icon /> Delete</DropdownMenuItem>
        </More>
      }
    >
      <span className="min-w-0 flex-1 truncate">{c.title}</span>
      {isWaiting(c.id) ? <span className="size-2 shrink-0 rounded-full bg-primary" title="Waiting for your go-ahead" /> : isRunning(c.id) ? <Loader2Icon className="!size-3.5 animate-spin text-muted-foreground" /> : null}
    </Row>
  );
}

/** A Teams chat linked to the project: violet, above its conversations; its dot says whether it is answered. */
function TeamsRow({ c, active, onOpen }: { c: LinkedChat; active: boolean; onOpen: () => void }) {
  return (
    <Row active={active} onClick={onOpen} nested title={`${c.name} (Teams): answers ${c.enabled ? "on" : "off"}${c.error ? ` — ${c.error}` : ""}`}>
      <span className="flex min-w-0 flex-1 items-center gap-1.5 text-[var(--teams)]"><MessagesSquareIcon className="!size-3.5" /><span className="truncate">{c.name}</span></span>
      {c.answering ? <Loader2Icon className="!size-3.5 animate-spin text-[var(--teams)]" /> : c.error ? <span className="size-2 shrink-0 rounded-full bg-destructive" /> : c.enabled ? <span className="size-2 shrink-0 rounded-full bg-[var(--teams)]" /> : null}
    </Row>
  );
}

const DAY = 86_400_000;
/** Today, yesterday, the last seven days, the last thirty, then by month. */
function byDate(list: ConversationRow[]) {
  const midnight = new Date().setHours(0, 0, 0, 0);
  const groups = new Map<string, ConversationRow[]>();
  for (const c of list) {
    const t = time(c.updated_at);
    const label = c.pinned ? "Pinned" : t.getTime() >= midnight ? "Today" : t.getTime() >= midnight - DAY ? "Yesterday" : t.getTime() >= midnight - 7 * DAY ? "Previous 7 days" : t.getTime() >= midnight - 30 * DAY ? "Previous 30 days" : t.toLocaleDateString(undefined, { month: "long", year: "numeric" });
    groups.set(label, [...(groups.get(label) ?? []), c]);
  }
  return [...groups];
}

type Found = { id: string; title: string; updated_at: string; project: string | null; project_kind: string | null; found: string | null };
function SearchDialog({ open, onOpenChange, onOpen }: { open: boolean; onOpenChange: (o: boolean) => void; onOpen: (id: string) => void }) {
  const [q, setQ] = useState("");
  const [list, setList] = useState<Found[]>();
  useEffect(() => {
    if (!open) return setQ("");
    let gone = false;
    const t = setTimeout(() => void get<Found[]>(`/conversations/search?q=${encodeURIComponent(q.trim())}`).then((l) => !gone && setList(l), () => !gone && setList([])), 150);
    return () => ((gone = true), clearTimeout(t));
  }, [q, open]);
  const go = (id: string) => (onOpenChange(false), onOpen(id));
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="top-[18%] max-w-xl translate-y-0 gap-0 rounded-3xl p-0">
        <DialogTitle className="sr-only">Search chats</DialogTitle>
        <div className="flex items-center gap-2.5 border-b px-5"><SearchIcon className="size-4.5 text-muted-foreground" /><input autoFocus value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => e.key === "Enter" && list?.[0] && go(list[0].id)} placeholder="Search chats" className="h-14 flex-1 bg-transparent text-[15px] outline-none" /></div>
        <div className="max-h-[50vh] overflow-y-auto p-2">
          {list?.map((c) => (
            <button key={c.id} onClick={() => go(c.id)} className="flex w-full flex-col rounded-xl px-3 py-2 text-left hover:bg-muted">
              <span className="flex w-full items-center gap-2"><span className="min-w-0 flex-1 truncate text-[14px]">{c.title}</span><span className="shrink-0 text-[11.5px] text-muted-foreground">{c.project_kind === "project" ? `${c.project} · ` : ""}{time(c.updated_at).toLocaleDateString(undefined, { day: "numeric", month: "short" })}</span></span>
              {q.trim() && c.found && <span className="w-full truncate text-[12.5px] text-muted-foreground">{c.found}</span>}
            </button>
          ))}
          {list?.length === 0 && <div className="px-3 py-4 text-[13.5px] text-muted-foreground">Nothing found.</div>}
        </div>
      </DialogContent>
    </Dialog>
  );
}

export function Sidebar({ signedIn }: { signedIn?: boolean }) {
  useChatVersion();
  const navigate = useNavigate();
  const path = useLocation({ select: (l) => l.pathname });
  const search = useSearch({ strict: false }) as MainSearch;
  const [folded, setFolded] = useLocal("sidebar-folded", typeof window !== "undefined" && window.innerWidth < 900);
  const projects = useProjects();
  const chats = useConversations();
  const teams = useLinkedChats();
  const [opened, setOpened] = useState<Set<number>>(new Set());
  const [searching, setSearching] = useState(false);
  const [making, setMaking] = useState(false);
  const [editing, setEditing] = useState<Project>();
  const main = path === "/";
  const current = main ? chats?.find((c) => c.id === search.c) : undefined;
  const openProject = main ? (search.p ?? teams.find((t) => t.id === search.t)?.projectId ?? (current?.project_kind === "project" ? (current.project_id ?? undefined) : undefined)) : undefined;
  useEffect(() => void (openProject && setOpened((o) => (o.has(openProject) ? o : new Set(o).add(openProject)))), [openProject]);
  const go = (s: MainSearch) => void navigate({ to: "/", search: s });
  const gone = (id: string) => () => search.c === id && go({});
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      if (e.key.toLowerCase() === "k") (e.preventDefault(), setSearching(true));
      if (e.shiftKey && e.key.toLowerCase() === "o") (e.preventDefault(), go({}));
    };
    window.addEventListener("keydown", key);
    return () => window.removeEventListener("keydown", key);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const dot = signedIn === false && <span className="absolute -top-0.5 -right-0.5 size-2 rounded-full bg-primary ring-2 ring-sidebar" />;
  const dialogs = (
    <>
      <SearchDialog open={searching} onOpenChange={setSearching} onOpen={(c) => go({ c })} />
      <NewProjectDialog open={making} onOpenChange={setMaking} onMade={(p) => go({ p: p.id })} />
      {editing && <ProjectSettings project={editing} onOpenChange={() => setEditing(undefined)} onDeleted={() => openProject === editing.id && go({})} />}
    </>
  );
  if (folded)
    return (
      <nav className="flex w-14 shrink-0 flex-col items-center gap-1 border-r bg-sidebar py-2.5" aria-label="Main">
        <Button variant="ghost" size="icon" title="Open the sidebar" aria-label="Open the sidebar" onClick={() => setFolded(false)}><PanelLeftOpenIcon /></Button>
        <Button variant="ghost" size="icon" title="New chat" aria-label="New chat" onClick={() => go({})}><SquarePenIcon /></Button>
        <Button variant="ghost" size="icon" title="Search chats" aria-label="Search chats" onClick={() => setSearching(true)}><SearchIcon /></Button>
        <div className="flex-1" />
        <Button variant="ghost" size="icon" title="Library" aria-label="Library" asChild><Link to="/library" search={{} as never}><LibraryIcon /></Link></Button>
        <Button variant="ghost" size="icon" title="Settings" aria-label="Settings" asChild><Link to="/settings" search={{} as never}><span className="relative"><SettingsIcon className="size-4" />{dot}</span></Link></Button>
        {dialogs}
      </nav>
    );
  const others = (chats ?? []).filter((c) => c.project_kind !== "project");
  return (
    <nav className="flex w-[264px] shrink-0 flex-col border-r bg-sidebar" aria-label="Main">
      <div className="flex h-12 shrink-0 items-center pr-2 pl-4">
        <span className="flex-1 text-[15px] font-semibold tracking-tight">Assistant</span>
        <Button variant="ghost" size="icon-sm" title="Fold the sidebar" aria-label="Fold the sidebar" onClick={() => setFolded(true)}><PanelLeftCloseIcon /></Button>
      </div>
      <div className="flex shrink-0 flex-col px-2 pb-2">
        <Row icon={<SquarePenIcon />} onClick={() => go({})} active={main && !search.c && !search.p && !search.t} title="Ctrl+Shift+O">New chat</Row>
        <Row icon={<SearchIcon />} onClick={() => setSearching(true)} title="Ctrl+K">Search chats</Row>
      </div>
      <div className="min-h-0 flex-1 overflow-y-auto px-2 pb-3">
        <div className="px-2.5 pt-2 pb-1 text-[12px] font-medium text-muted-foreground">Projects</div>
        <Row icon={<FolderPlusIcon />} onClick={() => setMaking(true)}>New project</Row>
        {projects?.map((p) => {
          const isOpen = opened.has(p.id);
          const linked = teams.filter((t) => t.projectId === p.id);
          const list = (chats ?? []).filter((c) => c.project_id === p.id);
          return (
            <div key={p.id}>
              <Row
                active={openProject === p.id && !search.c && !search.t}
                title={p.missing ? `Its folder is no longer there: ${p.path}` : p.path}
                icon={isOpen ? <FolderOpenIcon /> : <FolderIcon />}
                onClick={() => go({ p: p.id })}
                menu={
                  <>
                    {list.length + linked.length > 0 && <button aria-label={isOpen ? "Fold" : "Unfold"} onClick={() => setOpened((o) => (o.has(p.id) ? (o.delete(p.id), new Set(o)) : new Set(o).add(p.id)))} className="rounded-md p-1 text-muted-foreground opacity-0 group-hover:opacity-100 hover:text-foreground focus-visible:opacity-100"><ChevronRightIcon className={cn("size-4 transition-transform", isOpen && "rotate-90")} /></button>}
                    <More label={`Actions on ${p.name}`}>
                      <DropdownMenuItem onSelect={() => go({ p: p.id })}><SquarePenIcon /> New chat</DropdownMenuItem>
                      <DropdownMenuItem onSelect={() => setEditing(p)}><Settings2Icon /> Settings</DropdownMenuItem>
                      <DropdownMenuItem onSelect={() => tell(patch(`/projects/${p.id}`, { pinned: !p.pinned }))}>{p.pinned ? <PinOffIcon /> : <PinIcon />} {p.pinned ? "Unpin" : "Pin"}</DropdownMenuItem>
                    </More>
                  </>
                }
              >
                <span className={cn("min-w-0 flex-1 truncate", p.missing && "text-muted-foreground line-through")}>{p.name}</span>
              </Row>
              {isOpen && linked.map((t) => <TeamsRow key={t.id} c={t} active={main && t.id === search.t} onOpen={() => go({ t: t.id })} />)}
              {isOpen && list.map((c) => <ChatRow key={c.id} c={c} nested active={main && c.id === search.c} onOpen={() => go({ c: c.id })} onGone={gone(c.id)} />)}
            </div>
          );
        })}
        {byDate(others).map(([label, list]) => (
          <div key={label}>
            <div className="px-2.5 pt-4 pb-1 text-[12px] font-medium text-muted-foreground">{label}</div>
            {list.map((c) => <ChatRow key={c.id} c={c} active={main && c.id === search.c} onOpen={() => go({ c: c.id })} onGone={gone(c.id)} />)}
          </div>
        ))}
      </div>
      <div className="flex shrink-0 flex-col border-t p-2">
        <Row icon={<LibraryIcon />} active={path.startsWith("/library")} onClick={() => void navigate({ to: "/library", search: {} as never })}>Library</Row>
        <Row icon={<span className="relative"><SettingsIcon />{dot}</span>} active={path.startsWith("/settings")} onClick={() => void navigate({ to: "/settings", search: {} as never })} title={signedIn === false ? "Sign in to Microsoft" : undefined}>Settings</Row>
      </div>
      {dialogs}
    </nav>
  );
}
