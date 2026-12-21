/**
 * Chat: the general assistant, as in a classic AI chat, with every ability of the other screens — the library, the
 * models (DAX), the reports, the documents, the user's workbooks, analyses, presentations and Builder reports — files
 * attached and sent in the chat, and folders of the user's computer it reads and writes. Next to the conversation, a
 * viewer of tabs (a report, a pivot of a model, a document, a file…) opened and closed by the user or the assistant,
 * kept with the conversation.
 */
import { useEffect, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { BarChart3Icon, FileTextIcon, FlaskConicalIcon, FolderIcon, FolderPlusIcon, MessageCircleIcon, PlusIcon, PresentationIcon, SheetIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import type { ComputerFolder, ViewTab, Viewer } from "@shared/tabs";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { Empty } from "@/components/common";
import { Button } from "@/components/ui/button";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuLabel, DropdownMenuSeparator, DropdownMenuSub, DropdownMenuSubContent, DropdownMenuSubTrigger, DropdownMenuTrigger } from "@/components/ui/dropdown-menu";
import { TabBar, TabContent, newTabId } from "@/features/chat/viewer";
import { addComputerFolder, allowComputerFolder, computerActions, computerFolders, removeComputerFolder, useComputerFolders } from "@/features/folder/computer";
import { folderActions, foldersSupported } from "@/features/folder";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { errorText, patch } from "@/lib/api";
import { useRows } from "@/lib/db";

export const Route = createFileRoute("/chat")({ component: Chat, validateSearch: screenSearch });

type Named = { id: number; name?: string; title?: string };

/** The folders of the computer: added, allowed again after a reload (a click), removed. */
function FoldersMenu({ onOpen }: { onOpen: (folder: string) => void }) {
  const [names] = useComputerFolders();
  const [folders, setFolders] = useState<ComputerFolder[]>([]);
  const [open, setOpen] = useState(false);
  const refresh = () => void computerFolders().then(setFolders, () => undefined);
  useEffect(refresh, [names.join("|"), open]); // eslint-disable-line react-hooks/exhaustive-deps
  const add = async () => {
    try {
      const name = await addComputerFolder();
      toast.success(`"${name}" is open: the assistant can read and write its files.`);
      onOpen(name);
    } catch (e) {
      if ((e as Error).name !== "AbortError") toast.error(errorText(e));
    }
  };
  return (
    <DropdownMenu open={open} onOpenChange={setOpen}>
      <DropdownMenuTrigger asChild>
        <Button variant="outline" size="sm"><FolderIcon /> Folders{names.length ? ` (${names.length})` : ""}</Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end" className="w-80">
        <div className="px-2 py-1.5 text-[12px] text-muted-foreground">Folders of your computer the assistant may explore, read and write (Excel, JSON, CSV, markdown…; other files read as text or pictures). Edge or Chrome.</div>
        {folders.map((f) => (
          <DropdownMenuItem key={f.name} onSelect={(e) => (e.preventDefault(), f.access === "granted" ? (onOpen(f.name), setOpen(false)) : void allowComputerFolder(f.name).then(refresh))} className="group">
            <FolderIcon />
            <span className="min-w-0 flex-1 truncate">{f.name}</span>
            {f.access !== "granted" && <span className="rounded-full bg-warning/15 px-2 text-[11px] text-warning">{f.access === "none" ? "Not in this browser" : "Allow"}</span>}
            <button onClick={(e) => (e.stopPropagation(), void removeComputerFolder(f.name))} aria-label={`Remove ${f.name}`} className="opacity-0 group-hover:opacity-100"><Trash2Icon className="size-3.5" /></button>
          </DropdownMenuItem>
        ))}
        {folders.length > 0 && <DropdownMenuSeparator />}
        <DropdownMenuItem disabled={!foldersSupported()} onSelect={() => void add()}><FolderPlusIcon /> {foldersSupported() ? "Open a folder…" : "Needs Edge or Chrome"}</DropdownMenuItem>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/** Opens a tab on a row of the library or of the user's work. */
function OpenMenu({ onOpen }: { onOpen: (t: Omit<ViewTab, "id">) => void }) {
  const lists: { kind: ViewTab["kind"]; table: string; label: string; icon: React.ReactNode }[] = [
    { kind: "report", table: "report", label: "Report", icon: <BarChart3Icon /> },
    { kind: "document", table: "resource", label: "Document", icon: <FileTextIcon /> },
    { kind: "workbook", table: "workbook", label: "Workbook", icon: <SheetIcon /> },
    { kind: "presentation", table: "presentation", label: "Presentation", icon: <PresentationIcon /> },
    { kind: "analysis", table: "analysis", label: "Analysis", icon: <FlaskConicalIcon /> },
  ];
  return (
    <DropdownMenu>
      <DropdownMenuTrigger asChild>
        <Button variant="ghost" size="icon-sm" aria-label="Open a tab" title="Open a tab"><PlusIcon /></Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end" className="w-56">
        <DropdownMenuLabel className="text-[12px] font-normal text-muted-foreground">Show in a tab</DropdownMenuLabel>
        {lists.map((l) => <OpenList key={l.kind} {...l} onOpen={onOpen} />)}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

function OpenList({ kind, table, label, icon, onOpen }: { kind: ViewTab["kind"]; table: string; label: string; icon: React.ReactNode; onOpen: (t: Omit<ViewTab, "id">) => void }) {
  const [query, setQuery] = useState("");
  const { rows } = useRows<Named>(table, undefined, { limit: 300, search: query || undefined });
  return (
    <DropdownMenuSub>
      <DropdownMenuSubTrigger>{icon} {label}</DropdownMenuSubTrigger>
      <DropdownMenuSubContent className="max-h-[60vh] w-72 overflow-y-auto">
        <div className="px-2 pb-1.5"><input value={query} onChange={(e) => setQuery(e.target.value)} onKeyDown={(e) => e.stopPropagation()} placeholder="Search" className="input h-8 w-full text-[13px]" /></div>
        {(rows ?? []).map((r) => <DropdownMenuItem key={r.id} onSelect={() => onOpen({ kind, ref: r.id, title: r.name ?? r.title ?? `${label} ${r.id}` })}><span className="truncate">{r.name ?? r.title}</span></DropdownMenuItem>)}
        {rows && !rows.length && <div className="px-2 py-1.5 text-[13px] text-muted-foreground">None.</div>}
      </DropdownMenuSubContent>
    </DropdownMenuSub>
  );
}

function Chat() {
  // The viewer of the open conversation: from its row once read, kept here while it answers (a new one's tabs
  // follow it when its first message is sent).
  const [viewer, setViewer] = useState<Viewer & { of: string; loaded: boolean }>({ of: "", loaded: true, tabs: [] });
  const viewerRef = useRef(viewer);
  viewerRef.current = viewer;
  const chat = useChat({
    screen: "chat",
    scope: async () => ({ viewer: { tabs: viewerRef.current.tabs, active: viewerRef.current.active }, folders: await computerFolders() }),
    actions: () => ({ ...folderActions(), ...computerActions() }),
    onEffect: (name, data) => {
      const v = data as Viewer & { conversation?: string };
      if (name === "viewer" && v.conversation && (v.conversation === idRef.current || !viewerRef.current.of)) setViewer({ of: v.conversation, loaded: true, tabs: v.tabs, active: v.active });
    },
  });
  const id = chat.conversation?.id ?? "";
  const idRef = useRef(id);
  idRef.current = id;
  const saved = (chat.conversation as { tabs?: string | null } | undefined)?.tabs;
  useEffect(() => {
    if (viewer.of === id && viewer.loaded) return;
    // The first message of a new conversation: its tabs are those open now.
    if (!viewer.of && id && chat.running) return setViewer((v) => ({ ...v, of: id }));
    if (viewer.of === id && saved === undefined) return;
    let parsed: Viewer = { tabs: [] };
    try {
      if (saved) parsed = JSON.parse(saved);
    } catch {}
    setViewer({ of: id, loaded: saved !== undefined || !id, tabs: parsed.tabs ?? [], active: parsed.active });
  }, [id, saved]); // eslint-disable-line react-hooks/exhaustive-deps

  /** A change by the user: shown, and kept with the conversation. */
  const change = (next: Viewer) => {
    setViewer((v) => ({ ...v, ...next }));
    if (id) void patch(`/conversations/${id}`, { tabs: JSON.stringify(next) }).catch(() => undefined);
  };
  const open = (t: Omit<ViewTab, "id"> & { id?: string }) => {
    const same = viewer.tabs.find((x) => x.kind === t.kind && x.ref === t.ref && x.folder === t.folder && x.path === t.path && x.file?.id === t.file?.id && !t.markdown);
    if (same) return change({ tabs: viewer.tabs, active: same.id });
    const tab = { ...t, id: t.id ?? newTabId() } as ViewTab;
    change({ tabs: [...viewer.tabs, tab], active: tab.id });
  };
  const close = (tabId: string) => {
    const at = viewer.tabs.findIndex((t) => t.id === tabId);
    const tabs = viewer.tabs.filter((t) => t.id !== tabId);
    change({ tabs, active: viewer.active === tabId ? (tabs[Math.max(0, at - 1)]?.id ?? undefined) : viewer.active });
  };
  const active = viewer.tabs.find((t) => t.id === viewer.active) ?? viewer.tabs.at(-1);
  return (
    <Workspace
      screen="chat"
      title="Chat"
      actions={<FoldersMenu onOpen={(folder) => open({ kind: "folder", title: folder, folder })} />}
      scroll={false}
      chat={
        <ChatPanel
          chat={chat}
          screen="chat"
          accept="*/*"
          placeholder="Ask anything, attach files…"
          suggestions={["What reports and models do we have on sales?", "Summarize the documents about our budget process", "Read the Excel files of my folder and make a summary deck"]}
        />
      }
    >
      <div className="flex items-center gap-2 border-b px-4 py-2">
        {viewer.tabs.length ? <TabBar tabs={viewer.tabs} active={active?.id} onShow={(t) => change({ tabs: viewer.tabs, active: t })} onClose={close} /> : <div className="flex-1 text-[12.5px] text-muted-foreground">No tab open</div>}
        <OpenMenu onOpen={open} />
      </div>
      {active ? (
        <TabContent key={active.id} tab={active} onOpen={open} />
      ) : (
        <Empty icon={<MessageCircleIcon />} title="Ask anything">
          The assistant answers with every part of the app: Power BI models and reports, the documents, your workbooks, analyses and decks, the files you attach, and the folders of your computer you open (Folders). What it shows you opens here in tabs — or open one yourself with +.
        </Empty>
      )}
    </Workspace>
  );
}
