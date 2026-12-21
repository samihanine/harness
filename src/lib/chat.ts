/**
 * A screen's chat with its agent (the server runs it): the message goes to POST /api/chat with the screen's element
 * and what the user chose (scope), the answer streams back as events — text, tool steps, questions with buttons,
 * effects on the screen (an element created, a report to reload) and browser actions the server asks for (the
 * embedded report is here), answered at once. Conversations and their messages are kept in the server's database;
 * the open one is in the address (?c=…), so each tab has its own. Each conversation runs on its own: another can be
 * started or opened while one is answering. A conversation keeps the report's view (page, filters) of its last
 * answer and shows it again when it is opened.
 */
import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from "react";
import type { ChatEvent, ChatItem, ChatScope, FileRef, ItemRef, ScreenId } from "@shared/types";
import { download, errorText, get, patch, post } from "./api";
import { describeError } from "@/tools/browser/report-actions";
import { ensureFiles, readLocal, writeLocal } from "./store";
import { useScreenSearch } from "./params";
import { dbChanged } from "./db";

export type BrowserActions = Record<string, (args: any) => Promise<unknown>>;
type Assistant = Extract<ChatItem, { kind: "assistant" }>;
export type ConversationRow = { id: string; screen: ScreenId; item_kind: string | null; item_id: string | null; title: string; rating: "up" | "down" | null; comment: string | null; resources: string | null; inspirations: string | null; created_at: string; updated_at: string };
type Conversation = ConversationRow & { items: ChatItem[] };

/* ------------------- Conversations (the server's) and runs (this tab's) ------------------- */

type Run = { abort: AbortController; status?: string };
const runs = new Map<string, Run>();
/** Messages of the conversations opened here (a running one: as it streams). */
const messages = new Map<string, ChatItem[]>();
const listeners = new Set<() => void>();
let version = 0;
const changed = () => (version++, listeners.forEach((l) => l()));
const useVersion = () => useSyncExternalStore((l) => (listeners.add(l), () => void listeners.delete(l)), () => version);

const transcript = (items: ChatItem[]) =>
  items
    .map((i) => (i.kind === "user" ? `User: ${i.text}` : `Assistant: ${i.text}${i.ask ? `\n(asked: ${i.ask.questions.map((q) => q.question).join(" / ")})` : ""}`))
    .join("\n\n")
    .slice(-20_000);

export type ChatOptions = {
  screen: ScreenId;
  /** The element the screen shows (the assistant may change it when it is the user's). */
  item?: ItemRef;
  /** More of the scope: inspirations, files, Teams… (the documents chosen in the chat are added). */
  scope?: () => Partial<ChatScope> | Promise<Partial<ChatScope>>;
  actions?: () => BrowserActions;
  onEffect?: (name: string, data: unknown) => void;
  /** The report's view now (a bookmark state), kept with the conversation after each answer. */
  view?: () => Promise<string | undefined>;
  /** Shows a kept view again (the conversation was opened). */
  restoreView?: (state: string) => Promise<void>;
};

const itemKey = (i?: ItemRef) => (i ? `${i.kind}:${i.id}` : "none");

export function useChat(o: ChatOptions) {
  useVersion();
  const [search, setSearch] = useScreenSearch();
  const lastKey = (item?: ItemRef) => `chat:${o.screen}:${itemKey(item)}`;
  // The conversation just chosen here, shown at once (the address follows a moment later; choosing the one it already
  // has would not change it at all): the address wins again as soon as it changes.
  const [picked, setPicked] = useState<{ id: string; key: string }>();
  useEffect(() => setPicked(undefined), [search.c]);
  const currentId = picked && picked.key === lastKey(o.item) ? picked.id : (search.c ?? readLocal(lastKey(o.item), ""));
  const opts = useRef(o);
  opts.current = o;

  // Every conversation of the assistant (all items), the latest first; read again after each answer.
  const [list, setList] = useState<ConversationRow[]>([]);
  const [listVersion, setListVersion] = useState(0);
  useEffect(() => void get<ConversationRow[]>(`/conversations?screen=${o.screen}`).then(setList, () => undefined), [o.screen, listVersion]);
  const refreshList = useCallback(() => setListVersion((n) => n + 1), []);

  // The open conversation's messages (read once, then kept here).
  const [meta, setMeta] = useState<ConversationRow & { view?: string | null }>();
  useEffect(() => {
    setMeta(undefined);
    if (!currentId) return;
    let cancelled = false;
    get<ConversationRow & { view?: string | null; items: ChatItem[] }>(`/conversations/${currentId}`).then(
      (c) => {
        if (cancelled) return;
        if (!runs.has(c.id)) messages.set(c.id, c.items);
        setMeta(c);
        changed();
      },
      () => undefined,
    );
    return () => void (cancelled = true);
  }, [currentId]);
  const items = messages.get(currentId) ?? [];
  const row = meta?.id === currentId ? meta : list.find((c) => c.id === currentId);
  const conversation: Conversation | undefined = row ? { ...row, items } : runs.has(currentId) || items.length ? { id: currentId, screen: o.screen, item_kind: null, item_id: null, title: items.find((i) => i.kind === "user")?.text.slice(0, 80) ?? "Conversation", rating: null, comment: null, resources: null, inspirations: null, created_at: "", updated_at: "", items } : undefined;

  /** Opens a conversation (of another element: the screen shows it too), or a new one (""). */
  const select = useCallback(
    (id: string, item?: string) => {
      writeLocal(lastKey(opts.current.item), id);
      if (!item || item === String(opts.current.item?.id ?? "")) setPicked({ id, key: lastKey(opts.current.item) });
      setSearch({ c: id || undefined, ...(item && item !== String(opts.current.item?.id ?? "") ? { item } : {}) });
    },
    [setSearch], // eslint-disable-line react-hooks/exhaustive-deps
  );
  const newConversation = useCallback(() => select(""), [select]);

  // The view of an opened conversation shown again (once per opening).
  const restored = useRef<string>(undefined);
  useEffect(() => {
    if (!meta?.view || restored.current === meta.id || runs.has(meta.id)) return;
    restored.current = meta.id;
    void opts.current.restoreView?.(meta.view).catch(() => undefined);
  }, [meta?.id]); // eslint-disable-line react-hooks/exhaustive-deps

  const send = useCallback(
    async (text: string, files: FileRef[] = []) => {
      const { screen, item } = opts.current;
      if ((currentId && runs.has(currentId)) || (!text.trim() && !files.length)) return;
      const id = currentId || crypto.randomUUID();
      const before = messages.get(id) ?? [];
      const history = transcript(before);
      const answer: Assistant = { kind: "assistant", text: "", tools: [], running: true };
      const list = [...before, { kind: "user" as const, text, files: files.length ? files : undefined }, answer];
      messages.set(id, list);
      restored.current = id;
      select(id);
      const run: Run = { abort: new AbortController(), status: "Thinking…" };
      runs.set(id, run);
      changed();
      const setStatus = (s?: string) => ((run.status = s), changed());
      const ctrl = run.abort;
      // A note written after tool steps starts a new paragraph.
      let afterTool = false;
      const update = () => (messages.set(id, [...list.slice(0, -1), { ...answer, tools: [...answer.tools] }]), changed());
      try {
        const extra = (await opts.current.scope?.()) ?? {};
        const scope: ChatScope = { ...extra, item: extra.item ?? item, resources: extra.resources };
        await ensureFiles([...files, ...(scope.files ?? [])]);
        const r = await fetch("/api/chat", { method: "POST", signal: ctrl.signal, headers: { "Content-Type": "application/json" }, body: JSON.stringify({ conversationId: id, screen, message: text, files, scope, transcript: history || undefined }) });
        if (!r.ok || !r.body) throw new Error((await r.text()) || `Error ${r.status}`);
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
          let at: number;
          while ((at = buf.indexOf("\n\n")) >= 0) {
            const chunk = buf.slice(0, at);
            buf = buf.slice(at + 2);
            const line = chunk.split("\n").find((l) => l.startsWith("data: "));
            if (!line) continue;
            await handle(JSON.parse(line.slice(6)) as ChatEvent);
          }
        }
      } catch (e) {
        if (!ctrl.signal.aborted) answer.error = errorText(e);
        ctrl.abort();
      } finally {
        answer.running = false;
        for (const t of answer.tools) if (t.status === "running") t.status = "error";
        update();
        // The report's view kept with the conversation (shown again when it is opened).
        if (itemKey(opts.current.item) === itemKey(item) && opts.current.view) {
          const view = await opts.current.view().catch(() => undefined);
          if (view) await patch(`/conversations/${id}`, { view }).catch(() => undefined);
        }
        runs.delete(id);
        changed();
        refreshList();
        dbChanged();
      }

      async function handle(e: ChatEvent) {
        switch (e.type) {
          case "text":
            if (afterTool && answer.text && !answer.text.endsWith("\n")) answer.text += "\n\n";
            afterTool = false;
            answer.text += e.text;
            setStatus(undefined);
            return update();
          case "status":
            setStatus(e.label);
            return;
          case "tool": {
            const i = answer.tools.findIndex((t) => t.id === e.id);
            const step = { id: e.id, name: e.name, args: e.args, status: e.status, result: e.result, images: e.images, ms: e.ms };
            i >= 0 ? (answer.tools[i] = step) : answer.tools.push(step);
            afterTool = true;
            setStatus(e.status === "running" ? toolLabel(e.name) : "Thinking…");
            // The tables may have changed: the screen reads them again.
            if (e.status !== "running") dbChanged();
            return update();
          }
          case "client_tool": {
            // The screen may now show another element (the user switched): its report is not this conversation's.
            const here = itemKey(opts.current.item) === itemKey(item) || !item;
            const action = here ? opts.current.actions?.()[e.name] : undefined;
            const reply = action ? await action(e.args).then((result) => ({ result: result ?? null }), (err) => ({ error: describeError(err) })) : { error: here ? `This screen cannot do "${e.name}" (open the report first).` : "The user opened another element on this screen: this conversation's report is not shown any more. Say so and stop." };
            await post("/chat/tool-result", { callId: e.callId, ...reply }).catch(() => undefined);
            return;
          }
          case "effect":
            if (e.name === "ask") answer.ask = e.data as Assistant["ask"];
            else if (e.name === "file") answer.files = [...(answer.files ?? []), e.data as FileRef];
            else if (!item || itemKey(opts.current.item) === itemKey(item) || e.name === "item") opts.current.onEffect?.(e.name, e.data);
            return update();
          case "error":
            answer.error = e.error;
            return update();
          case "done":
          case "start":
            return;
        }
      }
    },
    [currentId, select, refreshList],
  );

  const stop = useCallback(() => runs.get(currentId)?.abort.abort(), [currentId]);
  const deleteConversation = useCallback(
    async (id: string) => {
      runs.get(id)?.abort.abort();
      await fetch(`/api/conversations/${id}`, { method: "DELETE" }).catch(() => undefined);
      messages.delete(id);
      refreshList();
      if (id === currentId) newConversation();
    },
    [currentId, newConversation, refreshList],
  );
  /** The user's feedback on the open conversation. */
  const rate = useCallback(async (p: { rating?: "up" | "down" | null; comment?: string | null }) => {
    if (!conversation) return;
    await patch(`/conversations/${conversation.id}`, p);
    setMeta((m) => (m ? { ...m, ...p } : m));
    refreshList();
  }, [conversation?.id]); // eslint-disable-line react-hooks/exhaustive-deps
  /** The open conversation as a JSON file: messages, steps, rating and comment. */
  const exportJson = useCallback(async () => {
    if (!conversation) return;
    const full = await get<Record<string, unknown>>(`/conversations/${conversation.id}`);
    const { view: _view, ...rest } = full;
    const name = `${conversation.screen}-${conversation.title.replace(/[^\p{L}\p{N}]+/gu, "-").slice(0, 40)}-${String(conversation.updated_at).slice(0, 10)}.json`;
    download(new Blob([JSON.stringify({ ...rest, exportedAt: new Date().toISOString() }, null, 2)], { type: "application/json" }), name);
  }, [conversation?.id]); // eslint-disable-line react-hooks/exhaustive-deps

  const running = !!currentId && runs.has(currentId);
  return {
    conversation,
    conversations: list,
    send,
    stop,
    running,
    status: running ? runs.get(currentId)?.status : undefined,
    /** Conversations answering now (also in the background). */
    isRunning: (id: string) => runs.has(id),
    select,
    newConversation,
    deleteConversation,
    rate,
    exportJson,
  };
}

/** What a running tool is doing, in words. */
export const toolLabel = (name: string) =>
  ({
    sql: "Working on the tables…",
    describe_tables: "Reading the tables…",
    run_dax: "Querying the model…",
    get_page_screenshot: "Taking a picture of the report…",
    get_visual_data: "Reading a visual's data…",
    get_slide_screenshot: "Drawing the slides…",
    get_table_data: "Computing the table…",
    create_report: "Creating the report…",
    import_file: "Importing the file…",
    read_powerpoint: "Reading the PowerPoint…",
    search_documents: "Searching the documents…",
    read_document: "Reading a document…",
    undo: "Undoing…",
    show_tab: "Opening a tab…",
    list_files: "Looking in the folder…",
    read_file: "Reading the file…",
    write_file: "Writing the file…",
    open_file: "Opening the file…",
    attach_file: "Preparing the file…",
  })[name] ?? "Working…";
