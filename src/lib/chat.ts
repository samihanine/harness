/**
 * The chat with the agent (the server runs it): the message goes to POST /api/chat with the open tabs, the answer
 * streams back as events — text, tool steps, questions with buttons, approvals asked (a script to run, files to
 * delete), effects on the screen (files changed, a tab to open) and browser actions the server asks for (the embedded
 * reports are here), answered at once. Conversations and their messages are kept in the server's database; the open one
 * is in the address (?c=…). Each runs on its own: another can be started or opened while one is answering.
 */
import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from "react";
import type { Approval, ChatEvent, ChatItem, FileRef } from "@shared/types";
import { closeTab, emptyViewer, movedTabs, openTab, type FileTab, type Viewer } from "@shared/tabs";
import { describeError } from "@/tools/browser/report-actions";
import { api, download, errorText, get, patch, post } from "./api";
import { ensureFiles } from "./store";
import { dbChanged } from "./db";
import { projectsChanged, useProjectsVersion } from "./projects";

export type BrowserActions = Record<string, (args: any) => Promise<unknown>>;
type Assistant = Extract<ChatItem, { kind: "assistant" }>;
export type ConversationRow = { id: string; title: string; pinned: number; rating: "up" | "down" | null; comment: string | null; project_id: number | null; project: string | null; project_kind: "project" | "scratch" | null; created_at: string; updated_at: string };

/* ------------------- Conversations (the server's) and runs (this tab's) ------------------- */

type Run = { abort: AbortController; status?: string; approval?: { callId: string; approval: Approval } };
const runs = new Map<string, Run>();
/** What is known here of the conversations opened: messages (a running one: as it streams), tabs. */
const messages = new Map<string, ChatItem[]>();
const viewers = new Map<string, Viewer>();
/** Conversations the server has a row of (a new one has none before its first message or file). */
const saved = new Set<string>();
const listeners = new Set<() => void>();
let version = 0;
const changed = () => (version++, listeners.forEach((l) => l()));
export const useChatVersion = () => useSyncExternalStore((l) => (listeners.add(l), () => void listeners.delete(l)), () => version);
export const isRunning = (id: string) => runs.has(id);
/** A conversation waiting for the user's go-ahead (seen in the sidebar). */
export const isWaiting = (id: string) => !!runs.get(id)?.approval;

/** The user's conversations, the pinned first then the latest (`project`: that project's). */
export function useConversations(project?: number) {
  const v = useProjectsVersion();
  const [list, setList] = useState<ConversationRow[]>();
  useEffect(() => void get<ConversationRow[]>(`/conversations${project ? `?project=${project}` : ""}`).then(setList, () => setList((l) => l ?? [])), [v, project]);
  return list;
}

export async function deleteConversation(id: string) {
  runs.get(id)?.abort.abort();
  await api(`/conversations/${id}`, { method: "DELETE" });
  messages.delete(id);
  viewers.delete(id);
  saved.delete(id);
  projectsChanged();
}

const viewerOf = (id: string) => viewers.get(id) ?? emptyViewer;
/** A change of the open tabs: shown, and kept with the conversation. */
export function setViewer(id: string, change: (v: Viewer) => Viewer) {
  const next = change(viewerOf(id));
  if (next === viewerOf(id)) return;
  viewers.set(id, next);
  changed();
  if (saved.has(id)) void patch(`/conversations/${id}`, { tabs: JSON.stringify(next) }).catch(() => undefined);
}

const transcript = (items: ChatItem[]) =>
  items
    .map((i) => (i.kind === "user" ? `User: ${i.text}` : `Assistant: ${i.text}${i.ask ? `\n(asked: ${i.ask.questions.map((q) => q.question).join(" / ")})` : ""}`))
    .join("\n\n")
    .slice(-20_000);

export type ChatOptions = {
  /** The conversation (a new one: an id of its own, without a row yet). */
  id: string;
  /** The project of a new conversation. */
  projectId?: number;
  /** A new conversation: nothing to read yet. */
  fresh?: boolean;
  /** The browser's actions on the reports of this conversation's tabs. */
  actions?: () => BrowserActions;
  onEffect?: (name: string, data: unknown) => void;
  /** The conversation has a row now: its address can be kept. */
  onSaved?: (id: string) => void;
};

export function useChat(o: ChatOptions) {
  useChatVersion();
  const { id } = o;
  const opts = useRef(o);
  opts.current = o;
  const lists = useProjectsVersion();
  const [meta, setMeta] = useState<ConversationRow>();
  const [missing, setMissing] = useState(false);

  // The open conversation, read when opened (its messages then kept here) and when the lists change (name, project).
  useEffect(() => {
    let gone = false;
    setMissing(false);
    if (opts.current.fresh && !saved.has(id)) return setMeta(undefined);
    get<ConversationRow & { items: ChatItem[]; tabs: string | null }>(`/conversations/${id}`).then(
      (c) => {
        if (gone) return;
        saved.add(id);
        if (!runs.has(id)) messages.set(id, c.items);
        if (!viewers.has(id)) {
          let v = emptyViewer;
          try {
            const t = c.tabs ? (JSON.parse(c.tabs) as Viewer) : undefined;
            if (Array.isArray(t?.tabs)) v = { tabs: t.tabs.filter((x) => typeof x?.path === "string"), active: t.active };
          } catch {}
          viewers.set(id, v);
        }
        setMeta(c);
        changed();
      },
      () => !gone && !runs.has(id) && (setMeta(undefined), setMissing(true)),
    );
    return () => void (gone = true);
  }, [id, lists]);
  const items = messages.get(id) ?? [];
  const conversation = meta?.id === id ? meta : undefined;

  /** The conversation's folder: a new one gets its row (and its folder) now. */
  const ensure = useCallback(async () => {
    const { project_id } = await post<{ project_id: number }>("/conversations", { id, projectId: opts.current.projectId });
    const first = !saved.has(id);
    saved.add(id);
    if (first) (projectsChanged(), opts.current.onSaved?.(id));
    return project_id;
  }, [id]);

  const send = useCallback(
    async (text: string, files: FileRef[] = []) => {
      if (runs.has(id) || (!text.trim() && !files.length)) return;
      const before = messages.get(id) ?? [];
      const history = transcript(before);
      const answer: Assistant = { kind: "assistant", text: "", tools: [], running: true };
      const list = [...before, { kind: "user" as const, text, files: files.length ? files : undefined }, answer];
      messages.set(id, list);
      const run: Run = { abort: new AbortController(), status: "Thinking…" };
      runs.set(id, run);
      changed();
      opts.current.onSaved?.(id);
      const setStatus = (s?: string) => ((run.status = s), changed());
      const ctrl = run.abort;
      const update = () => (messages.set(id, [...list.slice(0, -1), { ...answer, tools: [...answer.tools] }]), changed());
      try {
        await ensureFiles(files);
        const r = await fetch("/api/chat", { method: "POST", signal: ctrl.signal, headers: { "Content-Type": "application/json" }, body: JSON.stringify({ conversationId: id, screen: "chat", message: text, files, scope: { viewer: viewerOf(id) }, projectId: opts.current.projectId, transcript: history || undefined }) });
        if (!r.ok || !r.body) throw new Error((await r.json().catch(() => undefined))?.error ?? `Error ${r.status}`);
        const reader = r.body.getReader();
        const dec = new TextDecoder();
        let buf = "";
        for (;;) {
          // The server sends a ping every 15 s: nothing for 45 s means the connection was lost (server restarted…).
          let timer: ReturnType<typeof setTimeout> | undefined;
          const silent = new Promise<never>((_, reject) => (timer = setTimeout(() => reject(new Error("The connection to the server was lost: send the message again.")), 45_000)));
          const { done, value } = await Promise.race([reader.read(), silent]).finally(() => clearTimeout(timer));
          if (done) break;
          buf += dec.decode(value, { stream: true });
          let end: number;
          while ((end = buf.indexOf("\n\n")) >= 0) {
            const chunk = buf.slice(0, end);
            buf = buf.slice(end + 2);
            const line = chunk.split("\n").find((l) => l.startsWith("data: "));
            if (line) handle(JSON.parse(line.slice(6)) as ChatEvent);
          }
        }
      } catch (e) {
        if (!ctrl.signal.aborted) answer.error = errorText(e);
        ctrl.abort();
      } finally {
        answer.running = false;
        for (const t of answer.tools) if (t.status === "running") t.status = "error";
        update();
        runs.delete(id);
        changed();
        projectsChanged();
        dbChanged();
      }

      function handle(e: ChatEvent) {
        switch (e.type) {
          case "start":
            // The row exists now (the sidebar shows it), its tabs were sent with the message.
            if (!saved.has(id)) (saved.add(id), projectsChanged());
            return;
          case "text":
            answer.text += e.text;
            setStatus(undefined);
            return update();
          case "status":
            return setStatus(e.label);
          case "tool": {
            const i = answer.tools.findIndex((t) => t.id === e.id);
            const step = { id: e.id, name: e.name, args: e.args, status: e.status, result: e.result, images: e.images, ms: e.ms };
            i >= 0 ? (answer.tools[i] = step) : answer.tools.push(step);
            setStatus(e.status === "running" ? toolLabel(e.name) : "Thinking…");
            // The Library's rows may have changed: read again.
            if (e.status !== "running" && /sql|layout/.test(e.name)) dbChanged();
            return update();
          }
          // Not awaited: the events that follow (a tab to open) may be what it waits for.
          case "client_tool":
            return void act(e.callId, e.name, e.args);
          case "approval":
            run.approval = { callId: e.callId, approval: e.approval };
            return setStatus("Waiting for your go-ahead");
          case "effect":
            return effect(e.name, e.data);
          case "error":
            answer.error = e.error;
            return update();
        }
      }
      async function act(callId: string, name: string, args: unknown) {
        // The browser's actions are the open conversation's: another one on screen does not show this one's reports.
        const action = opts.current.id === id ? opts.current.actions?.()[name] : undefined;
        const reply = action ? await action(args).then((result) => ({ result: result ?? null }), (err) => ({ error: describeError(err) })) : { error: opts.current.id === id ? `The screen cannot do "${name}".` : "The user is looking at another conversation: this one's report is not on screen now." };
        await post("/chat/tool-result", { callId, ...reply }).catch(() => undefined);
      }
      function effect(name: string, data: unknown) {
        if (name === "ask") return (answer.ask = data as Assistant["ask"]), update();
        if (name === "files" && Array.isArray(data)) {
          answer.changed = [...new Set([...(answer.changed ?? []), ...(data as string[])])];
          projectsChanged();
          update();
        }
        if (name === "tab") setViewer(id, (v) => openTab(v, data as FileTab));
        if (name === "close_tabs") setViewer(id, (v) => (data as string[]).reduce(closeTab, v));
        if (name === "moved") setViewer(id, (v) => movedTabs(v, (data as { from: string }).from, (data as { to: string }).to));
        if (name === "attached") {
          // The files sent are in the conversation's folder: their paths open them.
          const user = list[list.length - 2];
          if (user.kind === "user") list[list.length - 2] = { ...user, files: data as (FileRef & { path?: string })[] };
          projectsChanged();
          update();
        }
        if (opts.current.id === id) opts.current.onEffect?.(name, data);
      }
    },
    [id],
  );

  const stop = useCallback(() => runs.get(id)?.abort.abort(), [id]);
  /** The user's answer to an approval asked. */
  const answerApproval = useCallback(
    async (approved: boolean) => {
      const run = runs.get(id);
      const a = run?.approval;
      if (!run || !a) return;
      run.approval = undefined;
      run.status = approved ? "Working…" : "Thinking…";
      changed();
      await post("/chat/tool-result", { callId: a.callId, result: approved });
    },
    [id],
  );
  const update = useCallback(
    async (p: { title?: string; pinned?: boolean; rating?: "up" | "down" | null; comment?: string | null }) => {
      await patch(`/conversations/${id}`, p);
      projectsChanged();
    },
    [id],
  );
  /** The open conversation as a JSON file: messages, steps, rating and comment. */
  const exportJson = useCallback(async () => {
    const full = await get<Record<string, unknown> & { title: string }>(`/conversations/${id}`);
    download(new Blob([JSON.stringify({ ...full, exportedAt: new Date().toISOString() }, null, 2)], { type: "application/json" }), `${full.title.replace(/[^\p{L}\p{N}]+/gu, "-").slice(0, 60)}.json`);
  }, [id]);

  const run = runs.get(id);
  return { id, conversation, items, missing: missing && !items.length, running: !!run, status: run?.status, approval: run?.approval?.approval, viewer: viewerOf(id), setViewer: useCallback((f: (v: Viewer) => Viewer) => setViewer(id, f), [id]), ensure, send, stop, answerApproval, update, exportJson };
}
export type Chat = ReturnType<typeof useChat>;

/** A tool in words: what it is doing, and what it did (the app's tools and Claude Code's own). */
const TOOLS: Record<string, [string, string]> = {
  ask_user: ["Asking…", "Question"],
  list_files: ["Looking in the folder…", "Listed the files"],
  read_file: ["Reading a file…", "Read"],
  search_files: ["Searching the files…", "Searched the files"],
  write_file: ["Writing a file…", "Wrote"],
  edit_file: ["Changing a file…", "Changed"],
  move_file: ["Moving a file…", "Moved"],
  delete_files: ["Deleting files…", "Deleted"],
  run_script: ["Running a script…", "Ran a script"],
  undo_changes: ["Undoing…", "Undid a change"],
  open_tab: ["Opening a tab…", "Opened"],
  close_tabs: ["Arranging the tabs…", "Closed tabs"],
  create_document: ["Making a document…", "Made"],
  export_document: ["Exporting…", "Exported"],
  query_files: ["Querying the files…", "Queried files"],
  check_analysis: ["Checking the analysis…", "Checked the analysis"],
  excel_outline: ["Reading the workbook…", "Read the workbook"],
  read_excel: ["Reading cells…", "Read cells"],
  edit_excel: ["Changing the workbook…", "Changed the workbook"],
  report_outline: ["Reading the report…", "Read the report"],
  read_report_files: ["Reading the report's files…", "Read the report's files"],
  write_report_files: ["Changing the report…", "Changed the report"],
  add_report_visuals: ["Adding visuals…", "Added visuals"],
  preview_report: ["Showing the report…", "Showed the report"],
  get_report_screenshot: ["Taking a picture of the report…", "Looked at the report"],
  get_visual_data: ["Reading a visual's data…", "Read a visual's data"],
  get_report_view: ["Reading the report's view…", "Read the report's view"],
  set_report_view: ["Setting the report's view…", "Set the report's view"],
  report_link: ["Making a link…", "Made a link"],
  run_dax: ["Querying the model…", "DAX query"],
  get_slide_screenshot: ["Drawing the slides…", "Looked at the slides"],
  copy_layout: ["Copying a layout…", "Copied a layout"],
  read_powerpoint: ["Reading the PowerPoint…", "Read a PowerPoint"],
  sql: ["Working on the Library…", "Library query"],
  describe_tables: ["Reading the tables…", "Read the tables"],
  undo_sql: ["Undoing…", "Undid a Library change"],
  search_documents: ["Searching the documents…", "Searched the documents"],
  read_document: ["Reading a document…", "Read a document"],
  Read: ["Reading a file…", "Read"],
  Write: ["Writing a file…", "Wrote"],
  Edit: ["Changing a file…", "Changed"],
  MultiEdit: ["Changing a file…", "Changed"],
  NotebookEdit: ["Changing a notebook…", "Changed"],
  Bash: ["Running a command…", "Ran"],
  PowerShell: ["Running a command…", "Ran"],
  Glob: ["Looking for files…", "Looked for files"],
  Grep: ["Searching the files…", "Searched the files"],
  TodoWrite: ["Planning…", "Planned"],
  Task: ["Working with a helper…", "Asked a helper"],
  Agent: ["Working with a helper…", "Asked a helper"],
  WebSearch: ["Searching the web…", "Searched the web"],
  WebFetch: ["Reading a page…", "Read a page"],
  Skill: ["Reading a skill…", "Used a skill"],
};
const toolLabel = (name: string) => TOOLS[name]?.[0] ?? "Working…";
/** A finished step: what it did and on what ("Read · data/clients.csv"). */
export function stepLabel(name: string, args: unknown): { did: string; on?: string } {
  const a = (args ?? {}) as Record<string, unknown>;
  const on = a.purpose ?? a.path ?? a.file_path ?? a.file ?? a.report ?? a.deck ?? a.to ?? a.description ?? a.name ?? a.pattern ?? a.query ?? a.text ?? a.command;
  return { did: TOOLS[name]?.[1] ?? name.replace(/_/g, " "), ...(typeof on === "string" && on.length < 300 ? { on } : {}) };
}
