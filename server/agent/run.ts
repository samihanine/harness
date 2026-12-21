/**
 * The agent of every screen. One conversation per chat, kept on the server between messages (append-only,
 * so the provider's cache and thinking carry over). Each message: the model is called with the screen's
 * tools, the tools run, the results go back, until it answers or asks the user (`ask_user`: questions with
 * buttons, which ends the turn). The first message of a conversation always gets a clarification question
 * before anything is changed. The state the AI works on is never pasted into the prompt: it reads it in SQL
 * (server/db/sql.ts) and with the screen's tools; each message carries a reminder of what it may change, what is
 * read only, its tools and tables. Conversations and their messages are rows (the history, a restart).
 */
import { z } from "zod";
import type { ChatEvent, ChatItem, ChatRequest, FileRef, ItemRef } from "@shared/types";
import type { ConversationState, Tool, ToolContext, ToolOutput } from "@/tools/tool";
import { askUser } from "@/tools/common/ask-user";
import { tableText } from "@/tools/db/sql";
import { TABLES } from "../db/sql";
import { readStoredFile } from "../files";
import { settings } from "../settings";
import { providerFor } from "../llm";
import { AuthError, type Block, type Message, type ToolSpec } from "../llm/types";
import { runClaudeCode } from "../llm/claude-code";
import { screenAgent, type TurnInfo } from "./screens";
import { warmReport } from "../capture/browser";
import { currentUserId, row, rows, run } from "../db";
import { reportRef } from "../library/reports";
import { overview } from "../library/passages";
import { syncView } from "../trainer/view";
import { viewerOf, viewerText } from "@/tools/chat/viewer";
import { FIRST_QUESTION_REMINDER, NOT_ASKED_YET } from "@/prompts/common";
import type { MessengerCapabilities } from "@shared/messenger";

type Conversation = { state: ConversationState; messages: Message[]; system: string; resourcesKey: string; claudeSession?: string; provider: string; tokens: number; lastAt: number };
const conversations = new Map<string, Conversation>();

/** Past this many input tokens a conversation starts again from its transcript (calls stay fast). */
const RESTART_TOKENS = 350_000;
/** A tool's result at most: documents are read by parts and searched (search_documents, read_document), never whole. */
const RESULT_CHARS = 30_000;

/** Browser actions waiting for their result (POST /api/chat/tool-result). */
const waiting = new Map<string, { resolve: (v: unknown) => void; reject: (e: Error) => void }>();
export function browserResult(callId: string, result: unknown, error?: string) {
  const w = waiting.get(callId);
  if (!w) return false;
  waiting.delete(callId);
  error ? w.reject(new Error(error)) : w.resolve(result);
  return true;
}

/** Forgets conversations idle for hours (their transcript comes back from the browser if needed). */
setInterval(() => {
  for (const [id, c] of conversations) if (Date.now() - c.lastAt > 6 * 3600_000) conversations.delete(id);
}, 600_000).unref?.();

export const forgetConversation = (id: string) => conversations.delete(id);

const specOf = (t: Tool): ToolSpec => {
  const schema = z.toJSONSchema(t.args) as Record<string, unknown>;
  delete schema.$schema;
  return { name: t.name, description: t.description, schema };
};

const asText = (o: ToolOutput) => (typeof o === "string" ? o : o.text);
const cut = (t: string, max = RESULT_CHARS) => (t.length > max ? `${t.slice(0, max)}\n…[cut at ${max} characters]` : t);

/** Readable message of anything thrown (the Power BI client rejects plain objects). */
export function describeError(e: unknown): string {
  if (e instanceof Error) return e.message;
  if (e && typeof e === "object") {
    const o = e as Record<string, any>;
    return [o.message, o.detailedMessage].filter(Boolean).join(": ") || JSON.stringify(e).slice(0, 400);
  }
  return String(e);
}

/* --------------------------------- The conversation's row --------------------------------- */

type ConversationRow = { id: string; owner_id: number; screen: string; item_kind: string | null; item_id: string | null; title: string; created: string | null; resources: string | null };
const refs = (text: string | null) => (text ? text.split(/,\s*/).map((x) => x.split(":")).filter(([k, v]) => k && v).map(([kind, id]) => ({ kind, id: Number(id) }) as ItemRef) : []);
const refsText = (list: ItemRef[] | undefined) => (list?.length ? list.map((r) => `${r.kind}:${r.id}`).join(", ") : null);

/** The element a screen works on, checked: the user may see it (a report) or owns it (their work). */
function checkItem(item: ItemRef | undefined, userId: number) {
  if (!item) return undefined;
  const shared = item.kind === "report" || item.kind === "dataset" || item.kind === "layout" || item.kind === "resource";
  const ok = row(`SELECT 1 FROM ${item.kind} WHERE id = ? AND (${shared ? "public = 1 OR " : ""}owner_id = ?)`, item.id, userId);
  if (!ok) throw Object.assign(new Error(`No ${item.kind} ${item.id} for you.`), { status: 404 });
  return item;
}

/** Creates or updates the conversation's row (its element, inspirations and resources as chosen now). */
function conversationRow(req: ChatRequest, userId: number): ConversationRow {
  const was = row<ConversationRow>("SELECT * FROM conversation WHERE id = ?", req.conversationId);
  if (was && was.owner_id !== userId) throw Object.assign(new Error("This conversation is another user's."), { status: 403 });
  const item = req.scope.item;
  const resources = req.scope.resources?.length ? req.scope.resources.join(", ") : null;
  if (!was) {
    run("INSERT INTO conversation (id, owner_id, screen, item_kind, item_id, title, inspirations, resources) VALUES (?, ?, ?, ?, ?, ?, ?, ?)", req.conversationId, userId, req.screen, item?.kind ?? null, item ? String(item.id) : null, req.message.trim().replace(/\s+/g, " ").slice(0, 80) || "Conversation", refsText(req.scope.inspirations), resources);
  } else run("UPDATE conversation SET item_kind = coalesce(?, item_kind), item_id = coalesce(?, item_id), inspirations = ?, resources = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?", item?.kind ?? null, item ? String(item.id) : null, refsText(req.scope.inspirations), resources, req.conversationId);
  if (req.scope.viewer) run("UPDATE conversation SET tabs = ? WHERE id = ?", JSON.stringify(req.scope.viewer), req.conversationId);
  return row<ConversationRow>("SELECT * FROM conversation WHERE id = ?", req.conversationId)!;
}

/** Keeps the turn's messages (the history shows them; a conversation opened again starts from them). */
function keepMessages(conversationId: string, items: ChatItem[]) {
  const at = row<{ n: number }>("SELECT coalesce(max(position), -1) + 1 AS n FROM message WHERE conversation_id = ?", conversationId)!.n;
  items.forEach((m, i) => run("INSERT INTO message (conversation_id, position, role, text, data) VALUES (?, ?, ?, ?, ?)", conversationId, at + i, m.kind, m.text, JSON.stringify(m)));
}

/** The documents chosen in the chat: their names, sizes and sections (their text is read with search_documents / read_document). */
function resourcesText(ids: number[], userId: number) {
  if (!ids.length) return "";
  const lines = overview(userId, ids);
  return lines.length ? `The documents the user chose for this conversation (look in them first: search_documents with their ids, read_document for a part):\n${lines.join("\n")}` : "";
}

const label = (kind: string, id: number) => {
  const r = row<{ name: string }>(`SELECT ${kind === "presentation" || kind === "analysis" ? "title" : "name"} AS name FROM ${kind} WHERE id = ?`, id);
  return `${kind} ${id}${r ? ` "${r.name}"` : ""}`;
};

/** Put at the top of every message: what may be changed, what is read only, the tools, the tables. */
function reminder(t: TurnInfo, tools: Tool[], tables: string[], ctx: ToolContext) {
  const lines: string[] = [];
  const it = ctx.item;
  const writes = ctx.writable;
  if (it) {
    const mine = writes.some((w) => "kind" in w && w.kind === it.kind && Number(w.id) === it.id);
    const folder = it.kind === "report" && row<{ n: number }>("SELECT 1 AS n FROM report WHERE id = ? AND kind = 'pbix' AND folder_place IS NOT NULL", it.id);
    lines.push(`${mine ? "You may change" : "On screen (read only)"}: ${label(it.kind, it.id)}${folder ? " — a folder of PBIR files: report_outline, read_report_files, write_report_files / add_report_visuals, preview_report" : it.kind === "report" ? ` — its rows: WHERE report_id = ${it.id}` : it.kind === "presentation" ? ` — its rows: WHERE presentation_id = ${it.id}` : it.kind === "analysis" ? ` — its rows: WHERE analysis_id = ${it.id}` : it.kind === "workbook" ? " — an Excel file: excel_outline, read_excel, edit_excel, undo_excel" : ""}.`);
  } else if (writes.some((w) => "created" in w)) lines.push(`Nothing chosen yet: you may create ${writes.flatMap((w) => ("created" in w ? w.kinds : [])).join(" or ")} (INSERT its row: it becomes the conversation's).`);
  const made = [...new Map([...t.created, ...writes.flatMap((w) => ("kind" in w && w.kind !== "conversation" && w.kind !== "layout" ? [{ kind: w.kind, id: Number(w.id) } as ItemRef] : []))].map((c) => [`${c.kind}:${c.id}`, c])).values()];
  if (made.length && (t.scope.teams || ctx.conversation.screen === "chat")) lines.push(`Documents of this ${t.scope.teams ? "chat" : "conversation"} (you may change them): ${made.map((c) => label(c.kind, c.id)).join(", ")}.`);
  if (ctx.conversation.screen === "chat") {
    lines.push(`Viewer (the tabs next to the chat; show_tab / close_tabs):\n${viewerText(viewerOf(ctx))}`);
    const folders = t.scope.folders ?? [];
    lines.push(folders.length ? `Computer folders open in this chat (list_files, read_file, write_file): ${folders.map((f) => `"${f.name}"${f.access === "granted" ? "" : " (access to allow again by the user)"}`).join(", ")}.` : "No computer folder is open (the user adds one with Folders).");
  }
  if (writes.some((w) => "kind" in w && w.kind === "conversation")) lines.push(`Your conversation id: '${t.conversationId}' (its state rows).`);
  if (!writes.length) lines.push("Nothing can be changed here: read only.");
  const insp = t.scope.inspirations ?? [];
  if (insp.length) lines.push(`Read only (inspiration): ${insp.map((i) => label(i.kind, i.id)).join(", ")}.`);
  const count = row<{ n: number }>("SELECT count(*) AS n FROM resource WHERE public = 1 OR owner_id = ?", t.userId)!.n;
  if (count) lines.push(`Documents: ${count} in resource (SELECT id, name, description FROM resource to list them; search_documents by keywords, read_document by part — never SELECT their markdown).`);
  lines.push(`Tools: ${tools.map((x) => x.name).join(", ")}.`);
  lines.push(`Tables: ${tables.join(", ")} (describe_tables for the others).`);
  return lines.join("\n");
}

export async function runChat(req: ChatRequest, emit: (e: ChatEvent) => void, signal: AbortSignal) {
  const s = await settings();
  const userId = currentUserId();
  const agent = screenAgent(req.screen);
  const convRow = conversationRow(req, userId);
  const item = checkItem(req.scope.item ?? (convRow.item_kind ? ({ kind: convRow.item_kind, id: Number(convRow.item_id) } as ItemRef) : undefined), userId);
  const messenger = req.scope.teams ? row<{ enabled: number; can_dax: number; can_gif: number; can_excel: number; can_powerpoint: number; can_powerbi: number }>("SELECT * FROM messenger WHERE id = ? AND owner_id = ?", req.scope.teams.messengerId, userId) : undefined;
  if (req.scope.teams && !messenger) throw new Error("No such Teams assistant.");
  const capabilities: MessengerCapabilities | undefined = messenger ? { dax: !!messenger.can_dax, gif: !!messenger.can_gif, excel: !!messenger.can_excel, powerpoint: !!messenger.can_powerpoint, powerbi: !!messenger.can_powerbi } : undefined;
  const turn: TurnInfo = { conversationId: req.conversationId, userId, scope: req.scope, item, capabilities, created: refs(convRow.created) };
  const tools = agent.chatMember ? agent.tools(turn) : [askUser, ...agent.tools(turn)];
  const tables = agent.tables.filter((x) => TABLES[x]);
  let conv = conversations.get(req.conversationId);
  const provider = s.ai.provider;
  if (conv && conv.provider !== provider) conv = undefined; // another provider: restarted from the transcript
  if (!conv) {
    const before = rows<{ role: string; text: string }>("SELECT role, text FROM message WHERE conversation_id = ? ORDER BY position", req.conversationId);
    conv = {
      state: { id: req.conversationId, screen: req.screen, asked: before.length > 0 || !!req.transcript || !!agent.chatMember || !!agent.answersFirst, scratch: {} },
      messages: [],
      system: `${agent.system(turn)}\n\n# The tables of this screen\n\n${tables.map(tableText).join("\n\n")}`,
      resourcesKey: "",
      provider,
      tokens: 0,
      lastAt: Date.now(),
    };
    if (before.length && !req.transcript) conv.state.scratch.transcript = before.map((m) => `${m.role === "user" ? "User" : "Assistant"}: ${m.text}`).join("\n\n");
    conversations.set(req.conversationId, conv);
  }
  conv.lastAt = Date.now();
  conv.state.scratch.capabilities = capabilities;
  // The viewer as the browser has it now (the user may have closed or opened tabs since the last answer).
  delete conv.state.scratch.viewer;
  // A question was asked at the end of the last turn: this message is its answer.
  if (conv.state.scratch.askedPending) conv.state.asked = true;
  const runId = crypto.randomUUID();
  emit({ type: "start", runId, model: s.ai.model });
  // What the turn says, kept for the history.
  const answer: Extract<ChatItem, { kind: "assistant" }> = { kind: "assistant", text: "", tools: [] };
  const say = (e: ChatEvent) => {
    if (e.type === "text") answer.text += e.text;
    else if (e.type === "tool" && e.status !== "running") answer.tools.push({ id: e.id, name: e.name, args: e.args, status: e.status, result: e.result?.slice(0, 1500), images: e.images, ms: e.ms });
    else if (e.type === "ask") answer.ask = { message: e.message, questions: e.questions };
    else if (e.type === "effect" && e.name === "ask") answer.ask = e.data as typeof answer.ask;
    else if (e.type === "effect" && e.name === "file") answer.files = [...(answer.files ?? []), e.data as FileRef];
    else if (e.type === "error") answer.error = e.error;
    emit(e);
  };

  const ctx: ToolContext = {
    userId,
    scope: req.scope,
    item,
    writable: agent.writable(turn),
    conversation: conv.state,
    signal,
    effect: (name, data) => say({ type: "effect", name, data }),
    status: (label) => say({ type: "status", label }),
    browser: (action, args = {}) =>
      new Promise((resolve, reject) => {
        const callId = crypto.randomUUID();
        const timer = setTimeout(() => browserResult(callId, undefined, "The browser did not answer in 60 s (is the screen still open?)."), 60_000);
        waiting.set(callId, { resolve: (v) => (clearTimeout(timer), resolve(v)), reject: (e) => (clearTimeout(timer), reject(e)) });
        say({ type: "client_tool", callId, name: action, args });
        // The report on screen still loading: said in the chat while the browser waits for it.
        setTimeout(() => waiting.has(callId) && say({ type: "status", label: "Waiting for the report to finish loading on screen…" }), 2000);
      }),
  };

  // The user's message: what the screen holds, the message, its pictures and files.
  const content: Block[] = [];
  const notes: string[] = [];
  const transcript = req.transcript ?? conv.state.scratch.transcript;
  if (!conv.messages.length && transcript) notes.push(`Earlier in this conversation (the server restarted it):\n${String(transcript).slice(-20_000)}`);
  delete conv.state.scratch.transcript;
  // The documents chosen in the chat: given whole at the start, and again when the choice changes.
  const resourcesKey = (req.scope.resources ?? []).slice().sort().join(",");
  if (resourcesKey !== conv.resourcesKey) {
    const text = resourcesText(req.scope.resources ?? [], userId);
    if (text) notes.push(text);
    else if (conv.resourcesKey) notes.push("No document is chosen any more: forget the documents given before.");
    conv.resourcesKey = resourcesKey;
  }
  // The Trainer's view read from the screen (report_state rows) before the AI reads it.
  if (req.screen === "trainer" && item?.kind === "report") {
    const r = row<{ pbi_id: string | null; workspace_id: string | null; app_id: string | null }>("SELECT pbi_id, workspace_id, app_id FROM report WHERE id = ?", item.id);
    if (r?.pbi_id && !conv.messages.length) warmReport(reportRef(r));
    await syncView(req.conversationId, item.id, ctx.browser).catch((e) => notes.push(`The view on screen could not be read (${e instanceof Error ? e.message : e}): report_state may be out of date.`));
  }
  for (const f of req.files ?? []) {
    if (f.type.startsWith("image/")) {
      const { data } = await readStoredFile(f.id);
      content.push({ type: "image", mediaType: f.type, data: Buffer.from(data).toString("base64") });
      notes.push(`Picture attached: ${f.name}`);
    } else notes.push(`File attached: "${f.name}" (${f.type || "file"}, file id ${f.id})`);
  }
  if (!conv.state.asked) notes.push(NOT_ASKED_YET);
  content.unshift({ type: "text", text: [`<context>\n${reminder(turn, tools, tables, ctx)}\n</context>`, ...notes.map((n) => `<note>\n${n}\n</note>`), req.message].join("\n\n") });
  conv.messages.push({ role: "user", content });
  keepMessages(req.conversationId, [{ kind: "user", text: req.message, files: req.files }]);

  /** Runs one tool call: the first-message rule, arguments checked, output cut, every step shown. */
  const runTool = async (name: string, rawArgs: Record<string, unknown>, id: string): Promise<{ output: ToolOutput; isError: boolean }> => {
    const t = tools.find((x) => x.name === name);
    const started = Date.now();
    say({ type: "tool", id, name, args: rawArgs, status: "running" });
    let output: ToolOutput;
    let isError = false;
    try {
      if (!t) throw new Error(`No tool "${name}". Tools: ${tools.map((x) => x.name).join(", ")}.`);
      if (req.scope.teams) {
        // Settings changed while answering: a capability turned off, or the assistant disabled.
        const now = row<{ enabled: number }>("SELECT enabled FROM messenger WHERE id = ?", req.scope.teams.messengerId);
        if (!now?.enabled) throw new Error("The assistant was disabled.");
      }
      if (t.changes && !conv!.state.asked) throw new Error(NOT_ASKED_YET);
      const parsed = t.args.safeParse(rawArgs ?? {});
      if (!parsed.success) throw new Error(`Wrong arguments: ${parsed.error.issues.map((i) => `${i.path.join(".") || "args"}: ${i.message}`).join("; ")}`);
      try {
        output = await t.run(parsed.data, ctx);
      } catch (first) {
        // A read tool that failed on a passing network / service error is tried once more.
        if (t.changes || !/ECONNRESET|ETIMEDOUT|EAI_AGAIN|fetch failed|socket hang up|Stream closed|\b(429|502|503|504)\b/i.test(describeError(first))) throw first;
        await new Promise((r) => setTimeout(r, 1500));
        output = await t.run(parsed.data, ctx);
      }
      // The element the conversation now works on (created by a tool): kept with it.
      if (ctx.item && (ctx.item.kind !== item?.kind || ctx.item.id !== item?.id)) run("UPDATE conversation SET item_kind = ?, item_id = ? WHERE id = ?", ctx.item.kind, String(ctx.item.id), req.conversationId);
    } catch (e) {
      output = describeError(e);
      isError = true;
    }
    const text = cut(asText(output));
    const images = typeof output === "string" ? [] : (output.images ?? []);
    say({ type: "tool", id, name, args: rawArgs, status: isError ? "error" : "done", result: text.slice(0, 4000), images: images.length, ms: Date.now() - started });
    return { output: typeof output === "string" ? text : { text, images }, isError };
  };

  /** The turn's answer kept for the history, and the end said to the browser. */
  const finish = () => {
    keepMessages(req.conversationId, [answer]);
    emit({ type: "done", usage: conv!.tokens ? { input: conv!.tokens, output: 0 } : undefined });
  };
  try {
    if (provider === "claude-code") {
      const r = await runClaudeCode({ conv, tools, runTool, emit: say, signal, model: s.ai.model, effort: s.ai.effort, maxSteps: s.ai.maxSteps, config: s.ai.claudeCode, user: conv.messages.at(-1)! });
      conv.claudeSession = r.session;
      // Kept like any other answer (the history shows it after a reload).
      return finish();
    }
    const llm = providerFor(s, () => req.conversationId);
    const specs = tools.map(specOf);
    let reminded = false;
    for (let step = 0; ; step++) {
      if (signal.aborted) throw new Error("Stopped");
      if (step >= s.ai.maxSteps) {
        say({ type: "text", text: `\n\n(Stopped after ${s.ai.maxSteps} steps: Settings › AI › maximum steps.)` });
        break;
      }
      // While the first question is still owed, the text waits: an answer without it is sent back (not shown, so
      // it does not flash before the question's options).
      const hold = !conv.state.asked && !reminded;
      let held = "";
      const result = await llm.complete({ system: conv.system, messages: conv.messages, tools: specs, model: s.ai.model, effort: s.ai.effort, signal, onText: (t) => (hold ? (held += t) : say({ type: "text", text: t })) });
      conv.messages.push(result.message);
      const calls = result.message.content.filter((b) => b.type === "tool_call");
      const sendBack = hold && !calls.length && result.stop !== "refusal";
      // Text next to the question is dropped too: everything to say goes in its message.
      if (held && !sendBack && !calls.some((c) => c.name === askUser.name)) say({ type: "text", text: held });
      conv.tokens = result.usage?.input ?? conv.tokens;
      if (result.stop === "refusal") {
        say({ type: "text", text: "\n\n(The model declined this request.)" });
        break;
      }
      if (!calls.length) {
        // The first message of a conversation gets a clarification question: sent back once if missing.
        if (sendBack) {
          reminded = true;
          conv.messages.push({ role: "user", content: [{ type: "text", text: FIRST_QUESTION_REMINDER }] });
          continue;
        }
        break;
      }
      // In the order given: reads that follow each other run side by side, a change waits for what came before it.
      const outputs = new Map<string, Awaited<ReturnType<typeof runTool>>>();
      let group: typeof calls = [];
      const flush = async () => {
        await Promise.all(group.map(async (c) => outputs.set(c.id, await runTool(c.name, c.args, c.id))));
        group = [];
      };
      for (const c of calls) {
        if (tools.find((t) => t.name === c.name)?.changes) {
          await flush();
          outputs.set(c.id, await runTool(c.name, c.args, c.id));
        } else group.push(c);
      }
      await flush();
      conv.messages.push({
        role: "user",
        content: calls.map((c) => {
          const { output, isError } = outputs.get(c.id)!;
          const blocks: Extract<Block, { type: "tool_result" }>["content"] = [{ type: "text", text: asText(output) || "(done)" }];
          if (typeof output !== "string") for (const i of output.images ?? []) blocks.push({ type: "image", mediaType: i.mediaType, data: i.data });
          return { type: "tool_result", id: c.id, name: c.name, content: blocks, isError };
        }),
      });
      // A question to the user ends the turn: the answer is the next message.
      if (calls.some((c) => c.name === askUser.name && !outputs.get(c.id)!.isError)) break;
    }
    if (conv.tokens > RESTART_TOKENS) restart(conv);
  } catch (e) {
    if (e instanceof AuthError) say({ type: "error", error: e.message });
    else say({ type: "error", error: signal.aborted ? "Stopped." : describeError(e) });
    // A failed call leaves the conversation open on a tool call: closed so the next message can follow.
    const last = conv.messages.at(-1);
    if (last?.role === "assistant" && last.content.some((b) => b.type === "tool_call")) conv.messages.pop();
    if (conv.messages.at(-1)?.role === "user" && conv.messages.length) conv.messages.push({ role: "assistant", content: [{ type: "text", text: "(interrupted)" }] });
    keepMessages(req.conversationId, [answer]);
    return;
  }
  finish();
}

/** A long conversation starts again with its text only (the drafts and data stay in the state). */
function restart(conv: Conversation) {
  const text = conv.messages
    .flatMap((m) => m.content.filter((b) => b.type === "text").map((b) => `${m.role === "user" ? "User" : "Assistant"}: ${(b as { text: string }).text}`))
    .join("\n\n")
    .slice(-30_000);
  conv.messages = [{ role: "user", content: [{ type: "text", text: `<note>\nThe conversation so far (restarted to stay fast):\n${text}\n</note>\nContinue from here.` }] }, { role: "assistant", content: [{ type: "text", text: "Understood." }] }];
  conv.tokens = 0;
}
