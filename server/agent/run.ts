/**
 * The agent. A conversation works in a folder (its project's, or one of its own) and is kept on the server between
 * messages (append-only, so the provider's cache and thinking carry over; its messages are rows: the history, a
 * restart). Each message: the model is called with the tools, the tools run, the results go back, until it answers or
 * asks the user (`ask_user`: questions with buttons, which ends the turn). What needs the user's agreement (a script,
 * a deletion) waits for it in the middle of the turn. The state it works on is never pasted into the prompt: it reads
 * the files and the Library with its tools; each message carries a reminder of the folder, the open tabs and the tools.
 */
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { z } from "zod";
import type { Approval, ChatEvent, ChatItem, ChatRequest, FileRef } from "@shared/types";
import type { ConversationState, Tool, ToolContext, ToolOutput } from "@/tools/tool";
import { askUser } from "@/tools/common/ask-user";
import { NATIVE_TOOLS, listing } from "@/tools/files/files";
import { viewerOf, viewerText } from "@/tools/files/viewer";
import { tableText } from "@/tools/db/sql";
import { TABLES } from "../db/sql";
import { readStoredFile } from "../files";
import { settings } from "../settings";
import { providerFor } from "../llm";
import { AuthError, type Block, type Message, type ToolSpec } from "../llm/types";
import { runClaudeCode } from "../llm/claude-code";
import { screenAgent, type TurnInfo } from "./screens";
import { currentUserId, row, rows, run } from "../db";
import { overview } from "../library/passages";
import { folderOfConversation, freeName, NEW_TITLE, projectRow, resolvePath, type ProjectRow } from "../projects";
import { beginChange, endChange } from "../projects/versions";
import { REFUSED } from "@/prompts/common";
import { CLAUDE_CODE } from "@/prompts/chat";
import type { MessengerCapabilities } from "@shared/messenger";

type Conversation = { state: ConversationState; messages: Message[]; resourcesKey: string; provider: string; tokens: number; lastAt: number };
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

type ConversationRow = { id: string; owner_id: number; screen: string; project_id: number | null; title: string; claude_session: string | null };

const titled = (message: string) => message.trim().replace(/\s+/g, " ").slice(0, 80) || "Conversation";

/** Creates or updates the conversation's row (its project, its tabs as the browser has them now). */
function conversationRow(req: ChatRequest, userId: number): ConversationRow {
  const was = row<ConversationRow>("SELECT * FROM conversation WHERE id = ?", req.conversationId);
  if (was && was.owner_id !== userId) throw Object.assign(new Error("This conversation is another user's."), { status: 403 });
  if (!was) {
    if (req.projectId) projectRow(req.projectId);
    run("INSERT INTO conversation (id, owner_id, screen, project_id, title, resources) VALUES (?, ?, ?, ?, ?, ?)", req.conversationId, userId, req.screen, req.projectId ?? null, titled(req.message), req.scope.resources?.join(", ") || null);
  } else run("UPDATE conversation SET updated_at = CURRENT_TIMESTAMP, title = ? WHERE id = ?", was.title === NEW_TITLE ? titled(req.message) : was.title, req.conversationId);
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

/** The project's own instructions: those written in the app, and the folder's CLAUDE.md or AGENTS.md. */
async function projectText(p: ProjectRow) {
  if (p.kind === "teams") return "";
  const out: string[] = [];
  if (p.kind === "project") out.push(`# The project\n\n"${p.name}", the folder ${p.path}.`);
  if (p.instructions?.trim()) out.push(`Its instructions, from the user (follow them in every conversation):\n${p.instructions.trim()}`);
  for (const name of ["CLAUDE.md", "AGENTS.md"]) {
    const text = await readFile(join(p.path, name), "utf8").catch(() => "");
    if (text.trim()) {
      out.push(`The folder's ${name}:\n${text.trim().slice(0, 20_000)}`);
      break;
    }
  }
  const names = (kind: "report" | "dataset" | "resource") => {
    const ids = [...(p.favorites ?? "").matchAll(new RegExp(`\\b${kind}:(\\d+)`, "g"))].map((m) => Number(m[1]));
    return ids.length ? rows<{ id: number; name: string }>(`SELECT id, name FROM ${kind} WHERE id IN (${ids.join(",")}) AND (public = 1 OR owner_id = ?)`, p.owner_id).map((r) => `${kind} ${r.id} "${r.name}"`) : [];
  };
  const favorites = [...names("report"), ...names("dataset"), ...names("resource")];
  if (favorites.length) out.push(`The Library's items chosen for this project (use them first): ${favorites.join(", ")}.`);
  return out.join("\n\n");
}

/** Put at the top of every message: the folder and its files, the open tabs, what the Library holds, the tools. */
async function reminder(ctx: ToolContext, tools: Tool[], userId: number) {
  const lines: string[] = [];
  const files = await listing(ctx, { depth: 2, max: 60 }).catch(() => undefined);
  if (files) lines.push(files.lines.length ? `Files of the ${ctx.project.kind === "project" ? `project "${ctx.project.name}"` : "conversation's folder"}${files.more || files.truncated ? " (the first ones: list_files for the others)" : ""}:\n${files.lines.join("\n")}` : "The folder is empty.");
  if (!ctx.scope.teams) lines.push(`Tabs open next to the chat:\n${viewerText(viewerOf(ctx))}`);
  const count = (t: string, w = "") => row<{ n: number }>(`SELECT count(*) AS n FROM ${t} WHERE (public = 1 OR owner_id = ?)${w}`, userId)!.n;
  lines.push(`The Library: ${count("dataset")} semantic models, ${count("report", " AND kind = 'library'")} reports, ${count("resource")} documents (SELECT id, name, description FROM dataset / report / resource).`);
  lines.push(`Today: ${new Date().toISOString().slice(0, 10)}. Tools: ${tools.map((x) => x.name).join(", ")}.`);
  return lines.join("\n");
}

/** The files sent with a message, copied into the conversation's folder; a picture is also shown to the model. */
async function takeFiles(project: ProjectRow, conversationId: string, files: FileRef[], content: Block[], notes: string[]) {
  const kept: (FileRef & { path?: string })[] = [];
  for (const f of files) {
    const { data } = await readStoredFile(f.id);
    if (/^image\/(png|jpeg|gif|webp)$/.test(f.type)) content.push({ type: "image", mediaType: f.type, data: Buffer.from(data).toString("base64") });
    const path = await freeName(project, `attachments/${f.name.replace(/[\\/:*?"<>|]/g, "_")}`);
    const t = await beginChange(project, [path]);
    await mkdir(resolvePath(project, "attachments"), { recursive: true });
    await writeFile(resolvePath(project, path), data);
    await endChange(t, { label: `Attached ${f.name}`, conversationId });
    notes.push(`${f.type.startsWith("image/") ? "Picture" : "File"} attached: ${path}`);
    kept.push({ ...f, path });
  }
  return kept;
}

export async function runChat(req: ChatRequest, emit: (e: ChatEvent) => void, signal: AbortSignal) {
  const s = await settings();
  const userId = currentUserId();
  const agent = screenAgent(req.screen);
  const convRow = conversationRow(req, userId);
  const project = await folderOfConversation(req.conversationId);
  const messenger = req.scope.teams ? row<{ enabled: number; can_dax: number; can_gif: number; can_excel: number; can_powerpoint: number; can_powerbi: number }>("SELECT * FROM messenger WHERE id = ? AND owner_id = ?", req.scope.teams.messengerId, userId) : undefined;
  if (req.scope.teams && !messenger) throw new Error("No such Teams assistant.");
  const capabilities: MessengerCapabilities | undefined = messenger ? { dax: !!messenger.can_dax, gif: !!messenger.can_gif, excel: !!messenger.can_excel, powerpoint: !!messenger.can_powerpoint, powerbi: !!messenger.can_powerbi } : undefined;
  const turn: TurnInfo = { conversationId: req.conversationId, userId, scope: req.scope, capabilities };
  const provider = s.ai.provider;
  // Claude Code works in the folder with its own tools; the app gives the others.
  const native = provider === "claude-code" && !req.scope.teams;
  const tools = agent.tools(turn).filter((t) => !native || !NATIVE_TOOLS.has(t.name));
  const tables = agent.tables.filter((x) => TABLES[x]);
  const system = [agent.system(turn), native ? CLAUDE_CODE : "", `# The Library's tables\n\n${tables.map(tableText).join("\n\n")}`, await projectText(project)].filter(Boolean).join("\n\n");
  let conv = conversations.get(req.conversationId);
  if (conv && conv.provider !== provider) conv = undefined; // another provider: restarted from the transcript
  let transcript = "";
  if (!conv) {
    const before = rows<{ role: string; text: string }>("SELECT role, text FROM message WHERE conversation_id = ? ORDER BY position", req.conversationId);
    conv = { state: { id: req.conversationId, screen: req.screen, scratch: {} }, messages: [], resourcesKey: "", provider, tokens: 0, lastAt: Date.now() };
    transcript = req.transcript ?? before.map((m) => `${m.role === "user" ? "User" : "Assistant"}: ${m.text}`).join("\n\n");
    conversations.set(req.conversationId, conv);
  }
  conv.lastAt = Date.now();
  conv.state.scratch.capabilities = capabilities;
  // The viewer as the browser has it now (the user may have closed or opened tabs since the last answer).
  delete conv.state.scratch.viewer;
  const runId = crypto.randomUUID();
  emit({ type: "start", runId, model: s.ai.model });
  // What the turn says, kept for the history.
  const answer: Extract<ChatItem, { kind: "assistant" }> = { kind: "assistant", text: "", tools: [] };
  let toolsSince = false;
  const say = (e: ChatEvent) => {
    if (e.type === "text") {
      // What is said after a step is a paragraph of its own.
      if (toolsSince && answer.text && !answer.text.endsWith("\n") && e.text.trim()) e = { ...e, text: `\n\n${e.text}` };
      if (e.text.trim()) toolsSince = false;
      answer.text += e.text;
    } else if (e.type === "tool") toolsSince = true;
    if (e.type === "tool" && e.status !== "running") answer.tools.push({ id: e.id, name: e.name, args: e.args, status: e.status, result: e.result?.slice(0, 1500), images: e.images, ms: e.ms });
    else if (e.type === "ask") answer.ask = { message: e.message, questions: e.questions };
    else if (e.type === "effect" && e.name === "ask") answer.ask = e.data as typeof answer.ask;
    else if (e.type === "effect" && e.name === "files") answer.changed = [...new Set([...(answer.changed ?? []), ...(e.data as string[])])].slice(0, 200);
    else if (e.type === "error") answer.error = e.error;
    emit(e);
  };

  /** The user's yes or no, waited for as long as they take (the turn stopped: no). */
  const ask = (approval: Approval) =>
    new Promise<boolean>((resolve, reject) => {
      const callId = crypto.randomUUID();
      const stop = () => browserResult(callId, undefined, "Stopped.");
      signal.addEventListener("abort", stop, { once: true });
      const end = () => signal.removeEventListener("abort", stop);
      waiting.set(callId, { resolve: (v) => (end(), resolve(v === true)), reject: (e) => (end(), reject(e)) });
      if (signal.aborted) stop();
      else say({ type: "approval", callId, approval });
    });
  const ctx: ToolContext = {
    userId,
    scope: req.scope,
    project,
    writable: agent.writable(turn),
    conversation: conv.state,
    signal,
    approve: async (approval) => {
      if (req.scope.teams) throw new Error("Not possible in a Teams chat.");
      if (approval.kind === "script" && (await settings()).ai.scripts === "allow") return;
      if (!(await ask(approval))) throw new Error(REFUSED);
    },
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

  // The user's message: what is there now, the message, its pictures and files.
  const content: Block[] = [];
  const notes: string[] = [];
  const session = provider === "claude-code" ? convRow.claude_session : undefined;
  const earlier = transcript && `Earlier in this conversation (the server restarted it):\n${transcript.slice(-20_000)}`;
  if (earlier && !session) notes.push(earlier);
  // The documents chosen for a Teams assistant: said at the start, and again when the choice changes.
  const resourcesKey = (req.scope.resources ?? []).slice().sort().join(",");
  if (resourcesKey !== conv.resourcesKey) {
    const text = resourcesText(req.scope.resources ?? [], userId);
    if (text) notes.push(text);
    else if (conv.resourcesKey) notes.push("No document is chosen any more: forget the documents given before.");
    conv.resourcesKey = resourcesKey;
  }
  const chosen = req.scope.inspirations ?? [];
  if (chosen.length) notes.push(`You work with: ${chosen.map((i) => `${i.kind} ${i.id} "${row<{ name: string }>(`SELECT name FROM ${i.kind} WHERE id = ?`, i.id)?.name ?? "?"}"`).join(", ")}.`);
  const files = await takeFiles(project, req.conversationId, req.files ?? [], content, notes);
  if (files.length) say({ type: "effect", name: "attached", data: files });
  content.unshift({ type: "text", text: [`<context>\n${await reminder(ctx, tools, userId)}\n</context>`, ...notes.map((n) => `<note>\n${n}\n</note>`), req.message].join("\n\n") });
  conv.messages.push({ role: "user", content });
  keepMessages(req.conversationId, [{ kind: "user", text: req.message, files }]);

  /** Runs one tool call: arguments checked, output cut, every step shown. */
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
      await runClaudeCode({
        system, tools, runTool, emit: say, signal, native, project, conversationId: req.conversationId,
        model: s.ai.model, effort: s.ai.effort, maxSteps: s.ai.maxSteps, config: s.ai.claudeCode, user: conv.messages.at(-1)!, session, earlier: session ? earlier || undefined : undefined,
        approve: ctx.approve,
        onSession: (id) => run("UPDATE conversation SET claude_session = ? WHERE id = ?", id, req.conversationId),
      });
      // The session is Claude Code's: only what the app needs is kept here.
      conv.messages = [];
      return finish();
    }
    const llm = providerFor(s, () => req.conversationId);
    const specs = tools.map(specOf);
    for (let step = 0; ; step++) {
      if (signal.aborted) throw new Error("Stopped");
      if (step >= s.ai.maxSteps) {
        say({ type: "text", text: `\n\n(Stopped after ${s.ai.maxSteps} steps: Settings › AI › maximum steps.)` });
        break;
      }
      const result = await llm.complete({ system, messages: conv.messages, tools: specs, model: s.ai.model, effort: s.ai.effort, signal, onText: (t) => say({ type: "text", text: t }) });
      conv.messages.push(result.message);
      const calls = result.message.content.filter((b) => b.type === "tool_call");
      conv.tokens = result.usage?.input ?? conv.tokens;
      if (result.stop === "refusal") {
        say({ type: "text", text: "\n\n(The model declined this request.)" });
        break;
      }
      if (!calls.length) break;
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
