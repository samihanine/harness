/**
 * The Teams assistant: one chat (group or one-to-one) of the signed-in user, watched every few seconds with one
 * light call (its last message); new messages are read and given to the assistant with the conversation before
 * them. It answers when they concern it (its documents, its data, an earlier question, its name) — or says
 * nothing (NO_REPLY). Its answers are sent as the user, signed with its name, short (a chat), with data tables
 * and the mascot's GIFs. It never answers its own messages (their ids are kept), but may answer the user's.
 * It belongs to a project (its instructions, its Library items; set up in the project's settings). Its settings are
 * rows (messenger, messenger_chat: changed in the app or in SQL, `reloadMessengers`); each chat is answered or not;
 * what happened (log, messages sent, reading state) is kept in .local/teams.json. It runs as its owner.
 */
import { mkdir, rename, rm } from "node:fs/promises";
import { join } from "node:path";
import type { ChatEvent, FileRef } from "@shared/types";
import { saveFile } from "../files";
import { DEFAULT_MESSENGER, type ChatMessage, type LinkedChat, type MessengerConfig } from "@shared/messenger";
import { z } from "zod";
import { markdownHtml } from "./html";
import { DATA_DIR } from "../settings";
import { asUser, row, rows, run, sqlite } from "../db";
import { forgetConversation, runChat } from "../agent/run";
import { folderOfMessenger, projectRow } from "../projects";
import { chatIdOf, chatName, messageText, renewGifLinks, teamsApi, type ReplyRef, type TeamsMessage } from "./api";
import { mascotGif } from "./gifs";
import { attachmentData, capabilityOf, type AttachmentData, type AttachmentRequest } from "./documents";
import { kindOf } from "./attachments";
import { labelOfTool, THINKING, TYPING } from "./progress";
import { styleSources } from "./sources";

export type TeamsConfig = MessengerConfig;
/** What the assistant did on one look: its tools (with their failures), its raw reply, the GIF it asked for and what became of it. */
export type TeamsTrace = { tool: string; args: unknown; status: string; result?: string; ms?: number };
export type TeamsLog = { at: string; chat?: string; from: string; text: string; reply?: string; gif?: string; skipped?: string; error?: string; trace?: TeamsTrace[]; rawReply?: string; gifAsked?: string; notes?: string[]; ms?: number };
/** An answer that never reached the chat (the run or the sending failed): its messages, the documents it was attaching, why. */
type Undelivered = { messages: string[]; attachments: AttachmentRequest[]; reason: string; at: string };
/** What belongs to one watched chat: how far it was read, and what is pending in it. The rest of the state is shared by all the chats. */
type ChatState = { lastTime?: string; lastPreview?: string; seen?: string[]; undelivered?: Undelivered; limitNotice?: string };
type State = { chats: Record<string, ChatState>; sent: string[]; log: TeamsLog[]; replies: number[]; status?: string; lastMessage?: { at: string; text: string; gif?: string; files?: string[] } };

/** Microsoft not answering in time or throttling: worth sending again. */
const transient = (e: unknown) => !!(e as { transient?: boolean })?.transient || /did not answer|aborted|timed out|throttl|\b(429|502|503|504)\b/i.test(e instanceof Error ? e.message : String(e));
/** An answer that says a file comes with it. */
/** Pictures of the new messages given to the assistant at most. */
const MAX_PICTURES = 4;
const CLAIMS_FILE = /pi[eè]ces?[- ]jointes?|ci-joints?|\ben pj\b|\battached\b|\battachment\b|\bvoici (le|la|ton|votre) (fichier|pbix|rapport|classeur|présentation|pptx|excel)|\b(le|ce|votre|ton) (powerpoint|fichier|classeur|pbix|pptx)\b[^.\n]{0,40}\b(contient|est prêt|comprend)|\b(the|this|your) (powerpoint|file|workbook|deck)\b[^.\n]{0,40}\b(contains|is ready)/i;
const sameAttachment = (a: AttachmentRequest, b: AttachmentRequest) => a.projectId === b.projectId && a.path === b.path;

const FILE = join(DATA_DIR, "teams.json");
const escapeHtml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const patchSchema = z.object({
  enabled: z.boolean().optional(), chats: z.array(z.object({ id: z.string().min(1), name: z.string().optional(), enabled: z.boolean().optional() }).strict()).max(50).optional(),
  name: z.string().trim().min(1).max(100).optional(), description: z.string().optional(), instructions: z.string().optional(),
  maxPerHour: z.number().int().min(1).max(1000).optional(), checkSeconds: z.number().int().min(2).max(3600).optional(),
  mode: z.enum(["relevant", "all", "mentions"]).optional(), audience: z.enum(["all", "self"]).optional(),
  capabilities: z.object({ dax: z.boolean(), gif: z.boolean(), excel: z.boolean(), powerpoint: z.boolean(), powerbi: z.boolean(), files: z.boolean() }).optional(),
}).strict();

function makeBot(id: string, ownerId: number, initialConfig: TeamsConfig, initialState: Partial<State> = {}) {
let config: TeamsConfig = initialConfig;
let state: State = { sent: [], log: [], replies: [], ...initialState, chats: { ...initialState.chats } };
for (const c of config.chats) state.chats[c.id] ??= {};
/** The chats being looked at right now, and those whose answer is being prepared: each chat is handled on its own, in parallel with the others. */
const busyChats = new Set<string>();
const answeringChats = new Set<string>();
/** The last failure of each chat (live): a chat that fails does not stop the others. */
const errors = new Map<string, string>();
/** Live: when the chat was last looked at, and whether an answer is being prepared. */
let lastLook: string | undefined;
/** When each chat is looked at next: they are spread over the interval instead of all asked at once. */
const nextDue = new Map<string, number>();
const persist = persistAll;
/** What is said while Microsoft asks to wait. */
let waiting: string | undefined;
/** The last messages read of each chat, shared by the watching loop and the conversation shown in the app: Graph is asked once. */
const reads = new Map<string, { at: number; list: Promise<TeamsMessage[]> }>();
function readChat(chatId: string, maxAge = 0): Promise<TeamsMessage[]> {
  const kept = reads.get(chatId);
  if (kept && Date.now() - kept.at < maxAge) return kept.list;
  const read = { at: Date.now(), list: teamsApi().messages(chatId, 50) };
  reads.set(chatId, read);
  read.list.catch(() => {
    // What was read before stays shown while Microsoft asks to wait.
    if (reads.get(chatId) === read) kept ? reads.set(chatId, kept) : reads.delete(chatId);
  });
  return read.list;
}

async function status() {
  const used = state.replies.filter((t) => Date.now() - t < 3600_000);
  return {
    id, config, projectId: row<{ project_id: number | null }>("SELECT project_id FROM messenger WHERE id = ?", Number(id))?.project_id ?? undefined,
    log: state.log.slice(-40).reverse(),
    status: state.status,
    lastMessage: state.lastMessage,
    live: { lastCheck: lastLook, answering: answeringChats.size > 0, used: used.length, limit: config.maxPerHour, resetsAt: used.length ? new Date(Math.min(...used) + 3600_000).toISOString() : undefined },
  };
}

/** Everything the assistant did (its tools, failures, raw replies, GIFs), for download: the settings without secrets, the status, the log kept. */
async function history() {
  const used = state.replies.filter((t) => Date.now() - t < 3600_000).length;
  return { exportedAt: new Date().toISOString(), config, status: state.status, repliesLastHour: used, lastCheck: lastLook, log: [...state.log].reverse() };
}

/** Forgets the answers of the last hour: the hourly limit starts again from zero. */
async function resetLimit() {
  state.replies = [];
  for (const c of Object.values(state.chats)) c.limitNotice = undefined;
  await persist();
  return status();
}

async function update(patch: Partial<TeamsConfig>) {
  patch = patchSchema.parse(patch);
  if (patch.chats) patch.chats = [...new Map(patch.chats.map((c) => [c.id, c])).values()];
  writeConfig(Number(id), { ...config, ...patch });
  return adopt(readConfig(Number(id))!, patch.enabled);
}

/** Takes the settings the rows now hold (changed here, in the app or by SQL). */
async function adopt(next: TeamsConfig, enabling?: boolean) {
  const before = config.chats.map((c) => c.id);
  const answered = new Set(config.chats.filter((c) => c.enabled).map((c) => c.id));
  if (JSON.stringify(next) === JSON.stringify(config) && !enabling) return status();
  for (const c of before) forgetConversation(`teams:${id}:${c}`);
  const patch = { enabled: enabling ?? (next.enabled && !config.enabled) };
  config = next;
  const now = new Date().toISOString();
  // A chat that leaves is forgotten; one that arrives (or one watched for the first time): only the messages from now on.
  for (const c of before) if (!config.chats.some((x) => x.id === c)) (delete state.chats[c], errors.delete(c), reads.delete(c));
  for (const c of config.chats) {
    if (!before.includes(c.id)) state.chats[c.id] = { lastTime: now, seen: [] };
    // Answers turned on: to the messages from now on, not to those sent meanwhile.
    else if (c.enabled && !answered.has(c.id)) state.chats[c.id] = { lastTime: now, seen: [] };
    else if (patch.enabled && !state.chats[c.id]?.lastTime) state.chats[c.id] = { ...state.chats[c.id], lastTime: now };
  }
  state.status = config.chats.some((c) => c.enabled) ? "watching" : "off";
  await persist();
  return status();
}

/** Removes a chat from the ones watched, by its id or its name. */
async function removeChat(chat: string) {
  const wanted = chat.toLocaleLowerCase();
  const found = config.chats.find((c) => c.id === chat) ?? config.chats.find((c) => c.name?.toLocaleLowerCase() === wanted);
  if (!found) throw new Error(`This assistant does not watch "${chat}".`);
  return update({ chats: config.chats.filter((c) => c.id !== found.id) });
}

/** Adds the chat of a Teams link to the ones watched, after checking access to the chat and its messages. */
async function setChat(link: string) {
  const id = chatIdOf(link);
  const api = teamsApi();
  const signal = AbortSignal.timeout(20_000);
  let chat: Awaited<ReturnType<typeof api.chat>>;
  try {
    chat = await api.chat(id, signal).catch((e) => Promise.reject(new Error(`This chat cannot be opened with your account (${e instanceof Error ? e.message : e}).`)));
    await api.messages(id, 1, signal).catch((e) => Promise.reject(new Error(`This chat's messages cannot be read (${e instanceof Error ? e.message : e}).`)));
  } catch (e) {
    if (signal.aborted) throw Object.assign(new Error("Microsoft Teams did not respond within 20 seconds. Please try again."), { status: 504 });
    throw e;
  }
  const chatKey = chat.id ?? id;
  // Answers start off: the user turns them on (they are sent in their name).
  const known = config.chats.find((c) => c.id === chatKey);
  return update({ chats: [...config.chats.filter((c) => c.id !== chatKey), { id: chatKey, name: chatName(chat), enabled: known?.enabled ?? false }] });
}

/** Teams' own HTML of a message and what goes with it, for the conversation shown in the app (the latest, or those before a time). */
async function messages(chatId: string, before?: string): Promise<ChatMessage[]> {
  if (!config.chats.some((c) => c.id === chatId)) throw new Error("This chat is not linked to this assistant.");
  // The latest ones are those the watching loop just read, or the last known ones while Microsoft asks to wait.
  const maxAge = Date.now() < pausedUntil ? Infinity : config.checkSeconds * 1000;
  const [me, list] = await Promise.all([teamsApi().me(), before ? teamsApi().messages(chatId, 50, undefined, before) : readChat(chatId, maxAge).catch((e) => {
    if (!throttled(e)) throw e;
    const until = wait(e);
    return reads.get(chatId)?.list ?? Promise.reject(new Error(until));
  })]);
  return list
    .filter((m) => m.messageType === "message" && !m.deletedDateTime)
    .sort((a, b) => a.createdDateTime.localeCompare(b.createdDateTime) || a.id.localeCompare(b.id))
    .map((m) => {
      const quoted = m.attachments?.find((a) => a.contentType === "messageReference");
      let quote: ChatMessage["quote"];
      try {
        const q = quoted?.content ? (JSON.parse(quoted.content) as { messagePreview?: string; messageSender?: { user?: { displayName?: string }; application?: { displayName?: string } } }) : undefined;
        if (q) quote = { from: q.messageSender?.user?.displayName ?? q.messageSender?.application?.displayName ?? "", text: q.messagePreview ?? "" };
      } catch {}
      const mine = m.from?.user?.id === me.id;
      return {
        id: m.id, at: m.createdDateTime, mine, quote,
        from: m.from?.user?.displayName ?? m.from?.application?.displayName ?? "",
        assistant: mine && (state.sent.includes(m.id) || /^🤖\s/.test(messageText(m))),
        html: m.body.contentType === "html" ? m.body.content : escapeHtml(m.body.content).replace(/\n/g, "<br>"),
        edited: !!m.lastEditedDateTime || undefined,
        files: (m.attachments ?? []).filter((a) => a.name && a.contentType !== "messageReference").map((a) => ({ name: a.name!, url: a.contentUrl?.startsWith("https://") ? a.contentUrl : undefined })),
      };
    });
}

/* ----------------------------------- Loop ----------------------------------- */

const line = (m: TeamsMessage, bot: string) => {
  const t = new Date(m.createdDateTime).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" });
  // The files of a message and where they are: a document to change is taken from that very message.
  const files = (m.attachments ?? []).filter((a) => a.name);
  const described = files.map((a) => `${a.name}${kindOf(a.name) ? ` (${kindOf(a.name)})` : " (unreadable type)"}`);
  return `[${t}] ${state.sent.includes(m.id) ? `${bot} (you)` : (m.from?.user?.displayName ?? "?")}: ${messageText(m).replace(/^🤖\s*\S+\s*/, "")}${files.length ? ` [📎 ${described.join(", ")} — attached to message id ${m.id}]` : ""}`;
};

/** One look at every watched chat, all at once (they share the assistant's hourly limit): nothing new (one light call each), or the new messages handled. A chat still being answered is not looked at again, and does not hold the others back. */
async function tick(only?: Set<string>) {
  if (!config.enabled) return;
  await Promise.all([...config.chats].filter((c) => c.enabled && !busyChats.has(c.id) && (!only || only.has(c.id))).map(async (chat) => {
    busyChats.add(chat.id);
    try {
      const error = await tickChat(chat.id, chat.name ?? chat.id);
      // Asked to wait is not a failure: the messages come with the next reading.
      if (error?.startsWith(LIMITED)) waiting = error;
      else if (error) errors.set(chat.id, error);
      else errors.delete(chat.id);
      if (!error) (pause = 0, waiting = undefined);
      if (bots.has(id) && config.enabled) state.status = errors.size ? `error: ${[...errors].map(([k, v]) => (config.chats.length > 1 ? `${config.chats.find((c) => c.id === k)?.name ?? k}: ${v}` : v)).join("; ")}` : (waiting ?? "watching");
    } finally {
      answeringChats.delete(chat.id);
      busyChats.delete(chat.id);
    }
  }));
}

/** One look at one chat. Returns its failure, if any: a chat that fails does not stop the others. */
async function tickChat(chatId: string, label: string): Promise<string | undefined> {
  const api = teamsApi();
  const cs = state.chats[chatId];
  if (!cs) return;
  const startingConfig = JSON.stringify(config);
  const current = () => bots.has(id) && state.chats[chatId] === cs && JSON.stringify(config) === startingConfig;
  try {
    // The newest messages directly: the chat's lastMessagePreview can lag tens of seconds behind.
    const latest = await readChat(chatId);
    if (!current()) return;
    lastLook = new Date().toISOString();
    const last = latest.reduce<TeamsMessage | undefined>((a, m) => (!a || m.createdDateTime > a.createdDateTime ? m : a), undefined);
    if (!last || last.id === cs.lastPreview) return;
    const recent = latest.filter((m) => m.messageType === "message" && !m.deletedDateTime).sort((a, b) => a.createdDateTime.localeCompare(b.createdDateTime) || a.id.localeCompare(b.id));
    const me = await teamsApi().me();
    if (!current()) return;
    const fresh = recent.filter((m) => {
      const text = messageText(m);
      return (text || m.attachments?.some((a) => a.name)) && (!cs.lastTime || m.createdDateTime >= cs.lastTime) && !cs.seen?.includes(m.id) && !wasSent(m.id) && !(m.from?.user?.id === me.id && /^🤖\s/.test(text)) && (config.audience !== "self" || m.from?.user?.id === me.id)
        && (config.mode !== "mentions" || text.toLocaleLowerCase().includes(config.name.toLocaleLowerCase()));
    });
    if (fresh.length) {
      answeringChats.add(chatId);
      // Messages of the same person sent in a row are answered once, to the last one, with the others as context.
      const groups: TeamsMessage[][] = [];
      for (const m of fresh) {
        const group = groups.at(-1);
        if (group && group[0].from?.user?.id === m.from?.user?.id) group.push(m);
        else groups.push([m]);
      }
      for (const group of groups) {
        const last = group.at(-1)!;
        await respond(group, recent.slice(0, recent.indexOf(last) + 1), chatId, label, cs);
        if (!current()) return;
        cs.lastTime = last.createdDateTime;
        cs.seen = [...(cs.seen ?? []), ...group.map((m) => m.id)].slice(-300);
        await persist();
      }
    }
    if (recent.length && (!cs.lastTime || recent.at(-1)!.createdDateTime > cs.lastTime)) cs.lastTime = recent.at(-1)!.createdDateTime;
    cs.seen = [...new Set([...(cs.seen ?? []), ...recent.filter((m) => m.createdDateTime === cs.lastTime).map((m) => m.id)])].slice(-300);
    cs.lastPreview = last.id;
    await persist();
  } catch (e) {
    const message = throttled(e) ? wait(e) : e instanceof Error ? e.message : String(e);
    const last = [...state.log].reverse().find((l) => l.chat === label);
    if (last && !last.reply && !last.skipped) last.error ??= message;
    await persist().catch((error) => console.error("Could not save messenger state:", error));
    return message;
  }
}
/** Answers one group of messages. The hourly limit is shared by chats answering at the same time: a slot is taken before the answer is prepared and given back when nothing is sent. */
async function respond(fresh: TeamsMessage[], recent: TeamsMessage[], chatId: string, chatLabel: string, cs: ChatState) {
  const slot: { at?: number; used: boolean } = { used: false };
  try {
    await prepareAnswer(fresh, recent, chatId, chatLabel, cs, slot);
  } finally {
    if (slot.at !== undefined && !slot.used) {
      const i = state.replies.indexOf(slot.at);
      if (i >= 0) state.replies.splice(i, 1);
    }
  }
}
async function prepareAnswer(fresh: TeamsMessage[], recent: TeamsMessage[], chatId: string, chatLabel: string, cs: ChatState, slot: { at?: number; used: boolean }) {
  const api = teamsApi();
  const startingConfig = JSON.stringify(config);
  const watched = () => config.enabled && config.chats.some((c) => c.id === chatId && c.enabled) && state.chats[chatId] === cs && bots.has(id) && JSON.stringify(config) === startingConfig;
  const text = fresh.map((m) => messageText(m)).join(" ");
  const started = Date.now();
  const entry: TeamsLog = { at: new Date().toISOString(), chat: chatLabel, from: [...new Set(fresh.map((m) => m.from?.user?.displayName ?? "?"))].join(", "), text: text.slice(0, 500) };
  state.log.push(entry);
  if (config.mode === "mentions" && !text.toLocaleLowerCase().includes(config.name.toLocaleLowerCase())) return void (entry.skipped = "not mentioned");
  state.replies = state.replies.filter((t) => Date.now() - t < 3600_000);
  if (state.replies.length >= config.maxPerHour) {
    entry.skipped = `limit of ${config.maxPerHour} answers an hour`;
    // Said once per window (and only to a message addressed to it): when it will answer again.
    const resetsAt = new Date(Math.min(...state.replies) + 3600_000);
    const addressed = config.mode !== "relevant" || text.toLocaleLowerCase().includes(config.name.toLocaleLowerCase());
    if (addressed && cs.limitNotice !== resetsAt.toISOString()) {
      const at = resetsAt.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" });
      const minutes = Math.max(1, Math.ceil((resetsAt.getTime() - Date.now()) / 60_000));
      const noticeHtml = `<p>🤖 <b>${escapeHtml(config.name)}</b></p><p>⏳ J'ai atteint ma limite de <b>${config.maxPerHour} réponse${config.maxPerHour > 1 ? "s" : ""} par heure</b>. Je pourrai de nouveau répondre à <b>${at}</b> (dans ${minutes} min).</p>`;
      try {
        const id = await api.send(chatId, noticeHtml);
        state.sent.push(id);
        cs.limitNotice = resetsAt.toISOString();
        (entry.notes ??= []).push(`Limit notice sent: answers again at ${at}`);
      } catch (e) {
        (entry.notes ??= []).push(`Limit notice not sent: ${e instanceof Error ? e.message : e}`);
      }
    }
    return;
  }
  slot.at = Date.now();
  state.replies.push(slot.at);
  const before = recent.filter((m) => !fresh.includes(m)).slice(-15);
  // An earlier answer that never reached the chat: said to the assistant (its conversation still holds that turn,
  // it must not believe it was sent), and, for the same message, its documents are attached again whatever it does.
  const ids = fresh.map((m) => m.id);
  const pending = cs.undelivered;
  const retrying = !!pending && pending.messages.some((m) => ids.includes(m));
  const undeliveredNote = pending
    ? `<note>\nYour previous answer${retrying ? " to this message" : ""} was NOT delivered to the chat (${pending.reason}): nobody saw it, no file was sent.${pending.attachments.length ? ` The documents it was attaching still exist (${pending.attachments.map((a) => a.path).join(", ")})${retrying ? " and are attached to this answer automatically" : ": call attach_document again to send one"}.` : ""} Never say it was already done or already attached: answer as if for the first time.\n</note>`
    : "";
  const message = [
    undeliveredNote,
    before.length ? `The conversation before (oldest first):\n${before.map((m) => line(m, config.name)).join("\n")}` : "",
    `New message${fresh.length > 1 ? "s" : ""} (ids ${ids.join(", ")}):\n${fresh.map((m) => line(m, config.name)).join("\n")}`,
    config.mode === "relevant" ? "Answer them now as the chat's assistant, or reply exactly NO_REPLY when nothing calls for you." : "Answer the new messages now.",
  ]
    .filter(Boolean)
    .join("\n\n");
  let reply = "";
  // What it said before using a tool ("I look at the model…"): not part of the message, unless nothing follows.
  let said = "";
  let gif: string | undefined;
  // Drawn (or read from the cache) as soon as it is asked for, while the answer is still being written.
  let gifBytes: Promise<Uint8Array | Error> | undefined;
  const attachments: AttachmentRequest[] = retrying ? [...pending!.attachments] : [];
  const asked: AttachmentRequest[] = [];
  const images: AttachmentData[] = [];
  // The live message: sent at once ("is typing"), edited with what the assistant does, then with its answer.
  const safeName = escapeHtml(config.name);
  const live = (label: string) => `<p>🤖 <b>${safeName}</b></p><p><i>${label}</i></p>`;
  const mentioned = text.toLocaleLowerCase().includes(config.name.toLocaleLowerCase());
  let liveId: string | undefined;
  let shown = TYPING;
  let dirty = false;
  let finished = false;
  let editing: Promise<void> | undefined;
  const target = fresh.at(-1)!;
  const quote: ReplyRef | undefined = target.from?.user ? { id: target.id, sender: target.from.user.displayName, senderId: target.from.user.id, preview: messageText(target) || "📎" } : undefined;
  if (api.edit && (config.mode !== "relevant" || mentioned)) {
    try {
      liveId = await api.send(chatId, live(TYPING), undefined, [], [], quote);
      state.sent.push(liveId);
    } catch (e) {
      (entry.notes ??= []).push(`Live message not sent: ${e instanceof Error ? e.message : e}`);
    }
  }
  // Edits are spaced out (Teams throttles them) and always show the latest label.
  const progress = (label: string) => {
    if (!liveId || finished || label === shown) return;
    shown = label;
    dirty = true;
    editing ??= (async () => {
      while (dirty && !finished) {
        dirty = false;
        await new Promise((r) => setTimeout(r, 1500));
        if (finished) break;
        await api.edit!(chatId, liveId!, live(shown), undefined, [], [], quote).catch(() => undefined);
      }
    })().finally(() => (editing = undefined));
  };
  const dropLive = async () => {
    finished = true;
    await editing;
    if (liveId) await api.remove?.(chatId, liveId).catch(() => undefined);
    liveId = undefined;
  };
  const emit = (e: ChatEvent) => {
    if (e.type === "text") (reply += e.text), progress(TYPING);
    else if (e.type === "effect" && e.name === "gif") ((gif = String(e.data)), (entry.gifAsked = gif), (gifBytes = mascotGif(gif).catch((error: unknown) => (error instanceof Error ? error : new Error(String(error))))));
    else if (e.type === "tool" && e.status === "running") (reply.trim() && (said = reply), (reply = ""), progress(labelOfTool(e.name)));
    else if (e.type === "tool") {
      (entry.trace ??= []).push({ tool: e.name, args: e.args, status: e.status, result: e.result?.slice(0, 1500), ms: e.ms });
      progress(THINKING);
    } else if (e.type === "effect" && e.name === "image") {
      const p = e.data as { name: string; mediaType: string; data: string };
      if (images.length < 4) images.push({ name: p.name, type: p.mediaType, data: new Uint8Array(Buffer.from(p.data, "base64")) });
    } else if (e.type === "effect" && e.name === "attachment") {
      const a = e.data as AttachmentRequest;
      asked.push(a);
      if (!attachments.some((x) => sameAttachment(x, a))) attachments.push(a);
    } else if (e.type === "error") entry.error = e.error;
  };
  // The pictures pasted in the new messages (screenshots…): given with the message, as a picture in the app's chat is.
  const pictures: FileRef[] = [];
  for (const m of fresh) {
    const got = pictures.length < MAX_PICTURES ? await api.pictures(chatId, m).catch(() => []) : [];
    for (const [i, p] of got.entries()) if (pictures.length < MAX_PICTURES) pictures.push(await saveFile(Buffer.from(p.data, "base64"), `teams-${m.id}-${i + 1}.${p.mediaType.split("/")[1]?.replace("jpeg", "jpg") ?? "png"}`, p.mediaType));
  }
  let given = false;
  const picturesOnce = () => (given || !pictures.length ? undefined : ((given = true), pictures));
  const ask = (text: string) => runChat({ conversationId: `teams:${id}:${chatId}`, screen: "teams", message: text, files: picturesOnce(), scope: { teams: { messengerId: Number(id), chat: chatLabel, chatId } } }, emit, new AbortController().signal);
  let delivered = false;
  try {
    await ask(message);
    if (entry.error) throw new Error(entry.error);
    // An answer announcing a file that no attach_document of this answer sends: asked once to send it, or to say so.
    if (!reply.trim()) reply = said;
    if (!attachments.length && CLAIMS_FILE.test(reply) && (config.capabilities.excel || config.capabilities.powerpoint || config.capabilities.powerbi)) {
      (entry.notes ??= []).push("The answer announced a file without attaching one: asked to attach it");
      entry.rawReply = reply.slice(0, 2000);
      reply = "";
      await ask("<note>\nYour answer says a file comes with it, but you did not call attach_document in this answer: no file would be sent (a file is only sent with the answer that calls attach_document, even if you attached it before). Call attach_document now with the document the request is about (for a PBIX sent in the chat, the .Report folder made from that very file), then write your answer again. If there is no document to send, write your answer again without announcing one.\n</note>");
      if (entry.error) throw new Error(entry.error);
      if (!attachments.length && CLAIMS_FILE.test(reply)) throw new Error("The answer still announces a file that was not attached: not sent, to avoid a false claim.");
    }
    if (!watched()) return void (entry.skipped = "messenger settings changed while preparing answer");
    reply = reply.trim();
    entry.rawReply = reply.slice(0, 2000);
    entry.ms = Date.now() - started;
    const silent = !reply || /^NO_REPLY\b/.test(reply);
    reply = reply.replace(/\s*NO_REPLY\s*$/, "");
    // A GIF asked for without a word is still sent (alone); NO_REPLY with a GIF is the GIF only.
    if (silent && !gif && !attachments.length && !images.length) return void ((entry.skipped = "nothing for it"), (cs.undelivered = undefined));
    if (silent) reply = "";
    // Real markdown (bold, lists, tables…) as the chat's HTML.
    const html = styleSources(markdownHtml(reply));
    const seconds = ((Date.now() - started) / 1000).toFixed(1);
    const signed = `<p>🤖 <b>${safeName}</b> <i>⏱ ${seconds} s</i></p><br>${reply ? html : ""}`;
    const drawn = gifBytes ? await gifBytes : undefined;
    const bytes = drawn instanceof Uint8Array ? drawn : undefined;
    if (drawn instanceof Error) (entry.notes ??= []).push(`GIF "${gif}" could not be made (${drawn.message}): sent without it`);
    if (attachments.some((a) => { const c = capabilityOf(a.path); return c && !config.capabilities[c]; })) throw new Error("An attachment capability was disabled before sending.");
    if (gif && !config.capabilities.gif) throw new Error("The GIF capability was disabled before sending.");
    if (retrying && pending!.attachments.some((a) => !asked.some((x) => sameAttachment(x, a)))) (entry.notes ??= []).push(`Attached again from the undelivered answer: ${pending!.attachments.map((a) => a.path).join(", ")}`);
    const files = await Promise.all(attachments.map(attachmentData));
    if (!watched()) return void (entry.skipped = "messenger settings changed while preparing attachments");
    // No more progress edits: the live message gets its final content.
    finished = true;
    await editing;
    // Microsoft not answering in time (sharing the files, reading the members) is sent again, a few seconds later.
    const retried = async <T,>(call: () => Promise<T>): Promise<T> => {
      for (let attempt = 0; ; attempt++) {
        try {
          return await call();
        } catch (e) {
          if (attempt >= 2 || !transient(e)) throw e;
          (entry.notes ??= []).push(`Sending failed (${e instanceof Error ? e.message : e}): tried again`);
          await new Promise((r) => setTimeout(r, attempt ? 10_000 : 3_000));
        }
      }
    };
    // The live message becomes the answer; when it cannot be edited (or was never sent), the answer is a new message.
    const send = async (gifBytes?: Uint8Array) => {
      if (liveId && api.edit) {
        try {
          await retried(() => api.edit!(chatId, liveId!, signed, gifBytes, files, images, quote));
          return liveId;
        } catch (e) {
          (entry.notes ??= []).push(`Editing the live message failed (${e instanceof Error ? e.message : e}): sent as a new message`);
        }
      }
      const sent = await retried(() => api.send(chatId, signed, gifBytes, files, images, quote));
      if (liveId) await api.remove?.(chatId, liveId).catch(() => undefined);
      return sent;
    };
    let sentId: string;
    let gifSent = !!bytes;
    try {
      sentId = await send(bytes);
    } catch (e) {
      if (!bytes) throw e;
      (entry.notes ??= []).push(`Sending with the GIF failed (${e instanceof Error ? e.message : e}): sent without it`);
      sentId = await send();
      gifSent = false;
    }
    delivered = true;
    cs.undelivered = undefined;
    if (!state.sent.includes(sentId)) state.sent.push(sentId);
    slot.used = true;
    state.replies[state.replies.indexOf(slot.at!)] = Date.now();
    state.lastMessage = { at: new Date().toISOString(), text: reply, gif: gifSent ? gif : undefined, files: files.map((f) => f.name) };
    Object.assign(entry, { reply: reply.slice(0, 800), gif: gifSent ? gif : undefined });
    if (files.length) (entry.notes ??= []).push(`Attachments sent: ${files.map((f) => f.name).join(", ")}`);
    if (images.length) (entry.notes ??= []).push(`Pictures sent: ${images.map((f) => f.name).join(", ")}`);
    if (gifSent) (entry.notes ??= []).push("GIF sent");
  } catch (e) {
    // Nothing reached the chat: remembered for the next attempt (the same message is looked at again).
    cs.undelivered = { messages: [...new Set([...(retrying ? pending!.messages : []), ...ids])], attachments, reason: e instanceof Error ? e.message : String(e), at: new Date().toISOString() };
    throw e;
  } finally {
    // No answer (nothing to say, an error, settings changed): the "is typing" message does not stay.
    if (!delivered) await dropLive();
  }
}
return {
  status, history, resetLimit, update, adopt, setChat, removeChat, messages, ownerId,
  /** What the sidebar says of a chat. */
  chat: (chatId: string) => ({ answering: answeringChats.has(chatId), error: errors.get(chatId) }),
  tick: (only?: Set<string>) => asUser(ownerId, () => tick(only)),
  data: () => ({ id, config, state: { ...state, sent: state.sent.slice(-300), log: state.log.slice(-60) } }),
  sent: (messageId: string) => state.sent.includes(messageId),
  named: (text: string) => text.startsWith(`🤖 ${config.name}`),
  scheduled() {
    const now = Date.now();
    if (now < pausedUntil) return;
    const every = Math.max(2, config.checkSeconds || 8) * 1000;
    // Each chat has its own turn, the first ones spread over the interval: three chats are not read in the same second.
    const on = config.chats.filter((c) => c.enabled);
    on.forEach((c, i) => { if (!nextDue.has(c.id)) nextDue.set(c.id, now + (i * every) / on.length); });
    const due = on.filter((c) => (nextDue.get(c.id) ?? 0) <= now && !busyChats.has(c.id));
    if (!due.length) return;
    for (const c of due) nextDue.set(c.id, now + every - 500);
    void asUser(ownerId, () => tick(new Set(due.map((c) => c.id))));
  },
};
}

type Bot = ReturnType<typeof makeBot>;
const bots = new Map<string, Bot>();
/** Graph throttling (429) or not answering: every chat waits, longer each time, instead of asking again at once. */
const throttled = (e: unknown) => (e as { status?: number })?.status === 429 || /\b429\b|throttl|still busy|did not answer in time/i.test(e instanceof Error ? e.message : String(e));
const LIMITED = "Microsoft limits the requests";
let pausedUntil = 0;
let pause = 0;
/** Says when the chats are read again. */
function wait(e: unknown) {
  // As long as Microsoft asks (10 minutes at most), at least longer than the last time.
  pause = Math.min(120_000, pause ? pause * 2 : 15_000);
  const asked = Math.min(600, (e as { retryAfter?: number })?.retryAfter ?? 0) * 1000;
  pausedUntil = Math.max(pausedUntil, Date.now() + Math.max(pause, asked));
  return `${LIMITED}: the chats are read again at ${new Date(pausedUntil).toLocaleTimeString("fr-FR")}.`;
}

/* --------------------------------- Settings in rows --------------------------------- */

type MessengerRow = { id: number; owner_id: number; name: string; description: string | null; instructions: string | null; enabled: number; mode: TeamsConfig["mode"]; audience: TeamsConfig["audience"]; max_per_hour: number; check_seconds: number; can_dax: number; can_gif: number; can_excel: number; can_powerpoint: number; can_powerbi: number; can_files: number };

/** An assistant's settings from its rows (undefined when it no longer exists). */
export function readConfig(id: number): TeamsConfig | undefined {
  const m = row<MessengerRow>("SELECT * FROM messenger WHERE id = ?", id);
  if (!m) return undefined;
  return {
    ...DEFAULT_MESSENGER,
    enabled: !!m.enabled, name: m.name, description: m.description ?? "", instructions: m.instructions ?? "",
    chats: rows<{ chat_id: string; name: string | null; enabled: number }>("SELECT chat_id, name, enabled FROM messenger_chat WHERE messenger_id = ? ORDER BY id", id).map((c) => ({ id: c.chat_id, name: c.name ?? undefined, enabled: !!c.enabled })),
    maxPerHour: m.max_per_hour, checkSeconds: m.check_seconds, mode: m.mode, audience: m.audience,
    capabilities: { dax: !!m.can_dax, gif: !!m.can_gif, excel: !!m.can_excel, powerpoint: !!m.can_powerpoint, powerbi: !!m.can_powerbi, files: !!m.can_files },
  };
}

/** Writes an assistant's settings to its rows. */
function writeConfig(id: number, c: TeamsConfig) {
  const b = (v: boolean) => (v ? 1 : 0);
  sqlite.transaction(() => {
    run("UPDATE messenger SET name = ?, description = ?, instructions = ?, enabled = ?, mode = ?, audience = ?, max_per_hour = ?, check_seconds = ?, can_dax = ?, can_gif = ?, can_excel = ?, can_powerpoint = ?, can_powerbi = ?, can_files = ? WHERE id = ?",
      c.name, c.description, c.instructions, b(c.enabled), c.mode, c.audience, c.maxPerHour, c.checkSeconds, b(c.capabilities.dax), b(c.capabilities.gif), b(c.capabilities.excel), b(c.capabilities.powerpoint), b(c.capabilities.powerbi), b(c.capabilities.files), id);
    // The rows of the chats that stay keep their id (the address of the conversation in the app).
    for (const x of rows<{ id: number; chat_id: string }>("SELECT id, chat_id FROM messenger_chat WHERE messenger_id = ?", id)) if (!c.chats.some((chat) => chat.id === x.chat_id)) run("DELETE FROM messenger_chat WHERE id = ?", x.id);
    for (const chat of c.chats) {
      const known = row<{ id: number }>("SELECT id FROM messenger_chat WHERE messenger_id = ? AND chat_id = ?", id, chat.id);
      if (known) run("UPDATE messenger_chat SET name = ?, enabled = ? WHERE id = ?", chat.name ?? null, b(!!chat.enabled), known.id);
      else run("INSERT INTO messenger_chat (messenger_id, chat_id, name, enabled) VALUES (?, ?, ?, ?)", id, chat.id, chat.name ?? null, b(!!chat.enabled));
    }
  })();
}

/* --------------------------------- What happened (file) --------------------------------- */

let loading: Promise<void> | undefined;
let savedStates: Record<string, Partial<State>> = {};
let persistence: Promise<void> = Promise.resolve();
async function load() {
  loading ??= (async () => {
    const f = Bun.file(FILE);
    if (await f.exists()) {
      const saved = await f.json() as { states?: Record<string, Partial<State>> };
      savedStates = saved.states ?? {};
    }
    // Each belongs to a project: one of its own when it has none yet.
    for (const m of rows<{ id: number; owner_id: number }>("SELECT id, owner_id FROM messenger WHERE project_id IS NULL AND owner_id IS NOT NULL")) await asUser(m.owner_id, () => folderOfMessenger(m.id));
    syncBots();
  })().catch((e) => { loading = undefined; throw e; });
  return loading;
}
/** The bots follow the rows: one per messenger, its settings taken again when they changed. */
function syncBots() {
  const list = rows<{ id: number; owner_id: number }>("SELECT id, owner_id FROM messenger WHERE owner_id IS NOT NULL");
  for (const id of [...bots.keys()]) if (!list.some((m) => String(m.id) === id)) bots.delete(id);
  for (const m of list) {
    const config = readConfig(m.id)!;
    const b = bots.get(String(m.id));
    if (b) void b.adopt(config).catch((e) => console.error("Messenger settings not taken:", e));
    else bots.set(String(m.id), makeBot(String(m.id), m.owner_id, config, savedStates[String(m.id)]));
  }
}
/** The rows of the assistants changed (in SQL, in the app): the bots take them. */
export async function reloadMessengers() {
  await load();
  syncBots();
}
async function persistAll() {
  const write = async () => {
    await mkdir(DATA_DIR, { recursive: true });
    const tmp = `${FILE}.${crypto.randomUUID()}.tmp`;
    for (const b of bots.values()) savedStates[b.data().id] = b.data().state;
    const text = JSON.stringify({ states: savedStates }, null, 1);
    try {
      await Bun.write(tmp, text);
      // Windows refuses the rename while another program (antivirus, editor) holds the file: tried again, then written in place.
      for (let attempt = 0; ; attempt++) {
        try {
          await rename(tmp, FILE);
          break;
        } catch (e) {
          if (!/^(EPERM|EBUSY|EACCES)$/.test((e as { code?: string }).code ?? "")) throw e;
          if (attempt >= 4) {
            await Bun.write(FILE, text);
            break;
          }
          await new Promise((r) => setTimeout(r, 50 * (attempt + 1)));
        }
      }
    } finally { await rm(tmp, { force: true }); }
  };
  const next = persistence.then(write, write);
  persistence = next.catch(() => undefined);
  return next;
}
const wasSent = (id: string) => [...bots.values()].some((b) => b.sent(id));
/** One of the user's assistants (another user's is not found). */
async function bot(id: string | number, userId: number) {
  await load();
  const b = bots.get(String(id));
  if (!b || b.ownerId !== userId) throw Object.assign(new Error("Messenger not found."), { status: 404 });
  return b;
}
export async function listTeams(userId: number) { await load(); return Promise.all([...bots.values()].filter((b) => b.ownerId === userId).map((b) => b.status())); }
/** The assistant of a project (made with its first linked chat; one per project). */
export async function createTeams(userId: number, projectId: number) {
  await load();
  const project = asUser(userId, () => projectRow(projectId));
  const known = row<{ id: number }>("SELECT id FROM messenger WHERE project_id = ?", project.id);
  const id = known?.id ?? row<{ id: number }>("INSERT INTO messenger (owner_id, name, description, project_id, enabled) VALUES (?, ?, ?, ?, 1) RETURNING id", userId, DEFAULT_MESSENGER.name, DEFAULT_MESSENGER.description, project.id)!.id;
  syncBots();
  return bots.get(String(id))!.status();
}
export async function deleteTeams(id: string | number, userId: number) {
  await bot(id, userId);
  run("DELETE FROM messenger WHERE id = ?", Number(id));
  syncBots();
  delete savedStates[String(id)];
  await persistAll();
}
export const teamsStatus = async (id: string | number, userId: number) => (await bot(id, userId)).status();
export const teamsHistory = async (id: string | number, userId: number) => (await bot(id, userId)).history();
export const resetTeamsLimit = async (id: string | number, userId: number) => (await bot(id, userId)).resetLimit();
export const updateTeams = async (patch: Partial<TeamsConfig>, id: string | number, userId: number) => (await bot(id, userId)).update(patch);
export const setTeamsChat = async (link: string, id: string | number, userId: number) => { const b = await bot(id, userId); return asUser(userId, () => b.setChat(link)); };
export const removeTeamsChat = async (chat: string, id: string | number, userId: number) => (await bot(id, userId)).removeChat(chat);

/* ------------------------------ The linked chats, as conversations of their project ------------------------------ */

type ChatRow = { id: number; chat_id: string; name: string | null; enabled: number; messenger_id: number; project_id: number };
const CHATS = "SELECT c.*, m.project_id FROM messenger_chat c JOIN messenger m ON m.id = c.messenger_id WHERE m.owner_id = ? AND m.project_id IS NOT NULL";
function chatRow(id: number, userId: number) {
  const c = row<ChatRow>(`${CHATS} AND c.id = ?`, userId, id);
  if (!c) throw Object.assign(new Error("This Teams chat is no longer linked."), { status: 404 });
  return c;
}
const linked = (c: ChatRow): LinkedChat => ({ id: c.id, messengerId: c.messenger_id, projectId: c.project_id, name: c.name ?? "Teams chat", enabled: !!c.enabled, ...(bots.get(String(c.messenger_id))?.chat(c.chat_id) ?? { answering: false }) });
export async function linkedChats(userId: number) { await load(); return rows<ChatRow>(`${CHATS} ORDER BY c.id`, userId).map(linked); }
/** A linked chat and its messages (the latest, or those before a time). */
export async function linkedChat(id: number, userId: number, before?: string) {
  const c = chatRow(id, userId);
  const b = await bot(c.messenger_id, userId);
  return { chat: linked(c), messages: await asUser(userId, () => b.messages(c.chat_id, before)) };
}
/** Turns the answers in a chat on or off. */
export async function answerChat(id: number, userId: number, enabled: boolean) {
  const c = chatRow(id, userId);
  const b = await bot(c.messenger_id, userId);
  await b.update({ chats: b.data().config.chats.map((x) => (x.id === c.chat_id ? { ...x, enabled } : x)) });
  return linked(chatRow(id, userId));
}
/** A picture pasted in a message of a linked chat. */
export async function chatPicture(id: number, userId: number, message: string, content: string) {
  const c = chatRow(id, userId);
  return asUser(userId, () => teamsApi().picture?.(c.chat_id, message, content));
}
export const teamsTick = async (id: string | number, userId: number) => (await bot(id, userId)).tick();
let timer: ReturnType<typeof setInterval> | undefined;
let renewals: ReturnType<typeof setInterval> | undefined;
/** The GIFs of the messages sent stay visible: their public links (capped at 30 days by the tenant) renewed every 12 hours. */
async function renewGifs() {
  await load();
  if (![...bots.values()].some((b) => b.data().config.capabilities.gif)) return;
  const n = await renewGifLinks();
  if (n) console.log(`Messenger: ${n} GIF link(s) renewed.`);
}
export function startTeams() {
  timer ??= setInterval(() => { void load().then(() => bots.forEach((b) => b.scheduled())).catch((e) => console.error("Messenger load failed:", e)); }, 1000);
  timer.unref?.();
  if (!renewals) {
    const run = () => void renewGifs().catch((e) => console.error("GIF links could not be renewed:", e instanceof Error ? e.message : e));
    setTimeout(run, 60_000).unref?.();
    renewals = setInterval(run, 12 * 3600_000);
    renewals.unref?.();
  }
}
