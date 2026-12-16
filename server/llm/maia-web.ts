/**
 * MAIA web: the chat of maia.lvmh.com used through its own API (maia-back.lvmh.com/api/v1), with the
 * Okta tokens of a signed-in session (VITE_MAIA_BEARER / VITE_MAIA_TOKENID, valid ~1 h, pasted again
 * in Settings › AI). That API is a plain chat: no tool calling. This wrapper rebuilds a general API on
 * top of it, all in this file:
 *   - `MaiaWebClient`: conversations, messages (SSE stream), documents (file upload);
 *   - `maiaWebChat`: the app's ChatProvider (server/llm/types.ts) with tool calls — a prompt around the
 *     conversation makes the model answer with one JSON object, either tool calls or the final answer;
 *   - `chatCompletions`: the same as an OpenAI-style "chat completions" call (tools, images, files).
 * One MAIA conversation is kept per app conversation: only the new messages are sent at each step.
 */
import { AuthError, type Block, type ChatProvider, type CompleteRequest, type CompleteResult, type Message, type ToolSpec } from "./types";

export const MAIA_WEB_URL = "https://maia-back.lvmh.com/api/v1";
/** "auto" lets MAIA choose the model (what its web page does). */
export const MAIA_WEB_MODELS = ["auto", "gpt-6.2-sol", "gemini-3.5-flash-lite", "gemini-4-argon", "claude-sonnet-5-5", "mistral-medium-3"];

/* ------------------------------- Credentials ------------------------------- */

export type MaiaWebCredentials = { bearer: string; tokenId: string; url: string; expiresAt?: number; user?: string };

function jwtPayload(token: string): Record<string, unknown> | undefined {
  try {
    return JSON.parse(Buffer.from(token.split(".")[1] ?? "", "base64url").toString("utf8"));
  } catch {
    return undefined;
  }
}

/** The tokens of a pasted .env text (VITE_MAIA_BEARER=…, VITE_MAIA_TOKENID=…, optional VITE_MAIA_URL=…). */
export function parseMaiaWebEnv(text: string): MaiaWebCredentials | undefined {
  const vars: Record<string, string> = {};
  for (const line of text.split(/\r?\n/)) {
    const m = line.match(/^\s*(?:export\s+)?([A-Za-z_][\w]*)\s*[=:]\s*(.*?)\s*$/);
    if (m) vars[m[1].toUpperCase()] = m[2].replace(/^(["'])(.*)\1$/, "$2");
  }
  const find = (re: RegExp) => Object.entries(vars).find(([k, v]) => re.test(k) && v)?.[1];
  const bearer = find(/BEARER|ACCESS_?TOKEN/)?.replace(/^Bearer\s+/i, "");
  const tokenId = find(/TOKEN_?ID|ID_?TOKEN/);
  if (!bearer || !tokenId) return undefined;
  const exps = [jwtPayload(bearer)?.exp, jwtPayload(tokenId)?.exp].filter((x): x is number => typeof x === "number");
  const p = jwtPayload(tokenId) ?? jwtPayload(bearer);
  return {
    bearer,
    tokenId,
    url: (find(/MAIA.*URL|BASE_?URL/) || MAIA_WEB_URL).replace(/\/+$/, ""),
    expiresAt: exps.length ? Math.min(...exps) * 1000 : undefined,
    user: typeof p?.email === "string" ? p.email : typeof p?.sub === "string" && p.sub.includes("@") ? p.sub : undefined,
  };
}

/** The freshest credentials among several .env texts (Settings, the .env file): the one that expires last. */
export function freshestCredentials(...texts: (string | undefined)[]) {
  return texts
    .map((t) => (t ? parseMaiaWebEnv(t) : undefined))
    .filter((c): c is MaiaWebCredentials => !!c)
    .sort((a, b) => (b.expiresAt ?? 0) - (a.expiresAt ?? 0))[0];
}

/* --------------------------------- Client ---------------------------------- */

export type SseEvent = { event: string; data: string };
export type MaiaWebAnswer = { text: string; model?: string; valid: boolean; usage?: { input: number; output: number } };

/** Server-sent events of a stream: "event:" and "data:" lines, several data lines joined with "\n". */
export async function* readSse(body: ReadableStream<Uint8Array>): AsyncGenerator<SseEvent> {
  const decoder = new TextDecoder();
  let buffer = "";
  const parse = (chunk: string): SseEvent | undefined => {
    let event = "message";
    const data: string[] = [];
    for (const line of chunk.split(/\r?\n/)) {
      if (line.startsWith("event:")) event = line.slice(6).trim();
      else if (line.startsWith("data:")) data.push(line.slice(line.startsWith("data: ") ? 6 : 5));
    }
    return data.length || event !== "message" ? { event, data: data.join("\n") } : undefined;
  };
  for await (const part of body as unknown as AsyncIterable<Uint8Array>) {
    buffer += decoder.decode(part, { stream: true });
    let i: number;
    while ((i = buffer.search(/\r?\n\r?\n/)) >= 0) {
      const chunk = buffer.slice(0, i);
      buffer = buffer.slice(i).replace(/^\r?\n\r?\n/, "");
      const e = parse(chunk);
      if (e) yield e;
    }
  }
  buffer += decoder.decode();
  const e = buffer.trim() ? parse(buffer) : undefined;
  if (e) yield e;
}

export class MaiaWebClient {
  constructor(private creds: MaiaWebCredentials, private fetcher: typeof fetch = fetch) {}

  private headers(extra: Record<string, string> = {}) {
    return { Authorization: `Bearer ${this.creds.bearer}`, Tokenid: this.creds.tokenId, Origin: "https://maia.lvmh.com", Referer: "https://maia.lvmh.com/", ...extra };
  }

  private async check(r: Response, what: string) {
    if (r.ok) return;
    const text = await r.text().catch(() => "");
    // The firewall in front of MAIA (Akamai) answers an HTML "Access Denied" page when too many calls come too fast.
    if (r.status === 403 && /Access Denied/i.test(text)) throw new Error("MAIA's firewall blocked the call (Access Denied, too many requests in a short time): wait a few minutes and try again.");
    if (r.status === 429) throw new Error("MAIA: too many requests, wait a moment and try again.");
    if (r.status === 401 || r.status === 403) throw new AuthError(`MAIA refused the tokens (HTTP ${r.status}${text ? ` ${text.slice(0, 160)}` : ""}): they have probably expired — paste the new VITE_MAIA_BEARER / VITE_MAIA_TOKENID in Settings › AI.`);
    throw Object.assign(new Error(`MAIA ${what}: HTTP ${r.status} ${text.slice(0, 300)}`), { status: r.status });
  }

  /** A new conversation; its id. */
  async createConversation(systemPrompt: string, name = "Assistant", signal?: AbortSignal): Promise<string> {
    const r = await this.fetcher(`${this.creds.url}/conversations`, { method: "POST", signal, headers: this.headers({ "Content-Type": "application/json" }), body: JSON.stringify({ name, system_prompt: systemPrompt }) });
    await this.check(r, "conversation");
    const j = (await r.json()) as Record<string, unknown>;
    const id = j.conversation ?? j.conversation_id ?? j.id;
    if (typeof id !== "string") throw new Error("MAIA: no conversation id in the answer.");
    return id;
  }

  /** A file added to the conversation (MAIA reads it for the next messages). */
  async uploadDocument(conversationId: string, file: { name: string; mediaType: string; data: Uint8Array | string }, signal?: AbortSignal) {
    const form = new FormData();
    form.append("document_type", "doc");
    const bytes = typeof file.data === "string" ? Buffer.from(file.data, "base64") : file.data;
    form.append("file", new Blob([new Uint8Array(bytes)], { type: file.mediaType }), file.name);
    const r = await this.fetcher(`${this.creds.url}/conversations/${conversationId}/documents`, { method: "POST", signal, headers: this.headers(), body: form });
    await this.check(r, "document");
    return (await r.json()) as { document_id: string; original_name?: string };
  }

  /** One message; the answer streamed (`onText` gets each piece). */
  async send(conversationId: string, message: string, opts: { model?: string; signal?: AbortSignal; onText?: (t: string) => void } = {}): Promise<MaiaWebAnswer> {
    const post = (model: string) =>
      this.fetcher(`${this.creds.url}/conversations/${conversationId}/messages`, {
        method: "POST",
        signal: opts.signal,
        headers: this.headers({ "Content-Type": "application/json", Accept: "text/event-stream" }),
        body: JSON.stringify({ message, model_name: model, style_id: "", data_sources: [], profile: null }),
      });
    let r = await post(opts.model || "auto");
    // A model name MAIA does not know: the automatic choice instead.
    if ((r.status === 400 || r.status === 422) && opts.model && opts.model !== "auto") r = await post("auto");
    await this.check(r, "message");
    if (!r.body) throw new Error("MAIA: empty answer.");
    const out: MaiaWebAnswer = { text: "", valid: true };
    for await (const e of readSse(r.body)) {
      if (e.event === "content") {
        out.text += e.data;
        opts.onText?.(e.data);
      } else if (e.event === "start" || e.event === "done") {
        const j = safeJson(e.data) as Record<string, any> | undefined;
        if (j?.model) out.model = j.model;
        if (e.event === "done") {
          out.valid = j?.valid !== false;
          if (j?.usage) out.usage = { input: j.usage.tokens_input ?? 0, output: j.usage.tokens_output ?? 0 };
        }
      } else if (e.event === "error") {
        const j = safeJson(e.data) as Record<string, any> | undefined;
        throw new Error(`MAIA: ${j?.message ?? j?.detail ?? e.data}`.slice(0, 400));
      }
    }
    return out;
  }
}

const safeJson = (s: string): unknown => {
  try {
    return JSON.parse(s);
  } catch {
    return undefined;
  }
};

/* ---------------------------- Tool-calling wrapper ---------------------------- */

/** The prompt around the conversation: the app's instructions, the tools, and the JSON answer format. */
export function wrapperPrompt(system: string, tools: ToolSpec[], withTools = true) {
  const toolList = tools.map((t) => `### ${t.name}\n${t.description}\nArguments (JSON schema): ${JSON.stringify(t.schema)}`).join("\n\n");
  return [
    "# How you answer (most important rule)",
    "You are the engine of an application. The application reads your reply as JSON: every reply is ONE JSON object and nothing else (no text before or after it, no code fence).",
    tools.length
      ? [
          "Two forms only:",
          '1. To use tools: {"tool_calls": [{"name": "<tool name>", "arguments": { ... }}]} — one or several calls, run in that order. The results come back in the next message as <tool_result name="…"> blocks; then reply again with JSON.',
          '2. When you are done: {"answer": "<your final answer to the user, in Markdown>"}',
          "The data of this application (figures, reports, models, documents) is only reachable through these tools: for any figure or fact about it, call a tool. Do NOT search the web and do not answer from general knowledge or public figures instead of calling a tool. Never invent a tool result.",
          "Never use this chat platform's own features: no file generation of your own (PowerPoint, Word, Excel, PDF), no plan to validate before making a file, no web search. The application makes every file from its rows, with its tools; a file you generate yourself never reaches the user.",
          "Arguments must follow each tool's JSON schema exactly. You may add a short \"thought\" string next to tool_calls (not shown to the user).",
        ].join("\n")
      : 'One form only: {"answer": "<your answer to the user, in Markdown>"}',
    "Escape the JSON strings properly (\\n for new lines, \\\" for quotes).",
    tools.length && withTools ? `# Tools\n\n${toolList}` : "",
    system ? `# Instructions of the application\n\n${system}` : "",
  ].filter(Boolean).join("\n\n");
}

/**
 * The object starting at the text's first "{" with its brackets put right: a closer that does not match the one
 * expected closes what is still open before it (`…"]}]}` missing the "}" of a call), and what is left open at the end
 * is closed. Models without native tools often drop one bracket in nested JSON with long strings.
 */
export function repairJson(text: string): string | undefined {
  const start = text.indexOf("{");
  if (start < 0) return undefined;
  const open: string[] = [];
  let out = "";
  let inString = false;
  for (let i = start; i < text.length; i++) {
    const c = text[i];
    if (inString) {
      out += c;
      if (c === "\\") out += text[++i] ?? "";
      else if (c === '"') inString = false;
      continue;
    }
    if (c === '"') inString = true;
    else if (c === "{" || c === "[") open.push(c === "{" ? "}" : "]");
    else if (c === "}" || c === "]") {
      if (!open.includes(c)) continue; // a closer with nothing to close: dropped
      while (open.at(-1) !== c) out += open.pop();
      open.pop();
      out += c;
      if (!open.length) return out;
      continue;
    }
    out += c;
  }
  return out + (inString ? '"' : "") + open.reverse().join("");
}

/** The first JSON object of a text (code fences, text around it and a missing or extra bracket tolerated). */
export function extractJson(text: string): Record<string, unknown> | undefined {
  const tries = [text.trim(), ...[...text.matchAll(/```(?:json)?\s*([\s\S]*?)```/g)].map((m) => m[1].trim())];
  for (const t of tries) {
    const j = safeJson(t);
    if (j && typeof j === "object" && !Array.isArray(j)) return j as Record<string, unknown>;
  }
  for (const t of tries) {
    const fixed = repairJson(t);
    const j = fixed && safeJson(fixed);
    if (j && typeof j === "object" && !Array.isArray(j) && ("tool_calls" in j || "tool_call" in j || "answer" in j)) return j as Record<string, unknown>;
  }
  // The first balanced {...}, strings taken into account.
  for (let start = text.indexOf("{"); start >= 0; start = text.indexOf("{", start + 1)) {
    let depth = 0;
    let inString = false;
    for (let i = start; i < text.length; i++) {
      const c = text[i];
      if (inString) {
        if (c === "\\") i++;
        else if (c === '"') inString = false;
      } else if (c === '"') inString = true;
      else if (c === "{") depth++;
      else if (c === "}" && --depth === 0) {
        const j = safeJson(text.slice(start, i + 1));
        if (j && typeof j === "object") return j as Record<string, unknown>;
        break;
      }
    }
  }
  return undefined;
}

type Parsed = { answer?: string; calls: { name: string; args: Record<string, unknown> }[] };

/** The reply as tool calls and / or an answer; undefined when it does not follow the format. */
export function parseReply(text: string, tools: ToolSpec[]): Parsed | undefined {
  const j = extractJson(text);
  if (!j) return undefined;
  const raw = (Array.isArray(j.tool_calls) ? j.tool_calls : j.tool_call ? [j.tool_call] : typeof j.name === "string" && tools.length ? [j] : []) as Record<string, unknown>[];
  const calls = raw
    .filter((c) => c && typeof c === "object")
    .map((c) => {
      const fn = (c.function ?? c) as Record<string, unknown>;
      let args = fn.arguments ?? fn.args ?? fn.parameters ?? fn.input ?? {};
      if (typeof args === "string") args = safeJson(args) ?? {};
      return { name: String(fn.name ?? ""), args: (args && typeof args === "object" ? args : {}) as Record<string, unknown> };
    })
    .filter((c) => c.name);
  const answer = typeof j.answer === "string" ? j.answer : typeof j.content === "string" ? j.content : typeof j.text === "string" ? j.text : undefined;
  if (!calls.length && answer === undefined) return undefined;
  return { answer, calls };
}

/** A block the wrapper also takes: a file (sent to MAIA as a document). */
export type FileBlock = { type: "file"; name: string; mediaType: string; data: string };
type AnyBlock = Block | FileBlock;
type AnyMessage = { role: "user" | "assistant"; content: AnyBlock[] };

const extOf = (mediaType: string) => mediaType.split("/")[1]?.replace("jpeg", "jpg").replace(/\W.*$/, "") || "bin";

/**
 * A message as text for MAIA; its pictures and files uploaded first. Without `upload` (history given again in a new
 * MAIA conversation) pictures are only mentioned and tool results cut to `maxResult` characters.
 */
async function renderMessage(m: AnyMessage, upload?: (f: { name: string; mediaType: string; data: string }) => Promise<void>, maxResult = Infinity) {
  if (m.role === "assistant") {
    const answer = m.content.filter((b) => b.type === "text").map((b) => (b as { text: string }).text).join("\n");
    const calls = m.content.filter((b) => b.type === "tool_call").map((b) => ({ name: (b as any).name, arguments: (b as any).args }));
    return JSON.stringify(calls.length ? { tool_calls: calls } : { answer });
  }
  const out: string[] = [];
  let n = 0;
  const attach = async (b: { type: string; mediaType: string; data: string; name?: string }) => {
    if (!upload) return `[${b.type === "image" ? "Picture" : "File"} seen earlier, not attached again]`;
    const name = b.name ?? `picture-${Date.now()}-${++n}.${extOf(b.mediaType)}`;
    await upload({ name, mediaType: b.mediaType, data: b.data });
    return `[${b.type === "image" ? "Picture" : "File"} attached to the conversation as the document "${name}"]`;
  };
  for (const b of m.content) {
    if (b.type === "text") out.push(b.text);
    else if (b.type === "image" || b.type === "file") out.push(await attach(b));
    else if (b.type === "tool_result") {
      const parts: string[] = [];
      for (const c of b.content) parts.push(c.type === "text" ? c.text : await attach(c));
      let result = parts.join("\n");
      if (result.length > maxResult) result = `${result.slice(0, maxResult)}\n…[cut: call the tool again for the rest]`;
      out.push(`<tool_result name="${b.name}" id="${b.id}" status="${b.isError ? "error" : "ok"}">\n${result}\n</tool_result>`);
    }
  }
  return out.join("\n\n");
}

const REMINDER = (tools: ToolSpec[]) =>
  tools.length
    ? `(Reply with ONE JSON object only: {"tool_calls": [...]} or {"answer": "..."}. Your tools are available and work: ${tools.map((t) => t.name).join(", ")} — call them for any data (never the web); a tool error is about that call's arguments: fix them and call again.)`
    : '(Reply with ONE JSON object only: {"answer": "..."}.)';
const REPAIR = (tools: boolean, call = false) =>
  `Your last reply could not be read: it must be ONE valid JSON object and nothing else — ${tools ? '{"tool_calls": [{"name": "...", "arguments": {...}}]} or ' : ""}{"answer": "..."}.${call ? " Your tool call is not valid JSON: count the brackets — each call is {\"name\": …, \"arguments\": {…}}, closed by its own }, then ] and } for the list and the object." : ""} Send it again in that format.`;
/** A reply of MAIA's own file generation (its plan to validate, its file): never seen by the app nor sent to the user. */
const NATIVE_FILE = /responsible for the generated file|un seul fichier par demande|one (single )?file per request|confirmez-vous le format (powerpoint|word|excel|pdf)|confirm the (powerpoint|word|excel|pdf) format/i;
const NATIVE_FIX = (tools: ToolSpec[]) =>
  `That reply used the chat platform's own file generation: the application cannot see that file and it never reaches the user. Do the work with the application's tools instead (${tools.map((t) => t.name).join(", ")}): reply with ONE JSON object, {"tool_calls": [...]} or {"answer": "..."}.`;
const FOOTER = /\n*You are responsible for the generated file[^\n]*/gi;
/** A reply that was meant as a tool call (whatever is wrong with its JSON). */
const looksLikeCall = (text: string) => /"tool_calls?"\s*:/.test(text);
const UNREADABLE_CALL = "I could not run the next step: my request to the tools was not valid JSON, twice. Ask me again to continue.";

type Session = { id: string; key: string; count: number; hash: string; chars: number; since: { sends: number; chars: number } };
const sessions = new Map<string, Session>();
const hashOf = (v: unknown) => Bun.hash(JSON.stringify(v)).toString(36);

/**
 * MAIA keeps only the end of a long conversation in the model's view: the first message (the protocol, the tools, the
 * app's instructions) drops out after a few big tool results, and the model then believes it has no tools. So the
 * instructions are given again at each user message and after a few steps, and a MAIA conversation that got too long
 * is started again with its history in short.
 */
const AGAIN_AFTER = { sends: 5, chars: 60_000 };
const MAX_CHARS = 250_000;
/** A tool result at most in a history given again (the model calls the tool again for more). */
const HISTORY_RESULT_CHARS = 2_000;
/** What a picture or file counts for in a MAIA conversation's length. */
const ATTACHMENT_CHARS = 3_000;

/** One step of a conversation with tools: the new messages sent, the reply read as tool calls or an answer. */
export async function completeWithTools(
  client: MaiaWebClient,
  req: { system: string; messages: AnyMessage[]; tools: ToolSpec[]; model?: string; signal?: AbortSignal; onText?: (t: string) => void; sessionKey?: string },
): Promise<{ message: Message; usage?: { input: number; output: number }; valid: boolean; model?: string }> {
  const key = hashOf([req.system, req.tools.map((t) => t.name)]);
  const known = req.sessionKey ? sessions.get(req.sessionKey) : undefined;
  const reuse = !!known && known.key === key && known.chars < MAX_CHARS && req.messages.length > known.count && hashOf(req.messages.slice(0, known.count)) === known.hash;
  // MAIA keeps its own system prompt and takes `system_prompt` as light custom instructions: the protocol,
  // the tools and the app's instructions go in the first message of each MAIA conversation too.
  const id = reuse ? known!.id : await client.createConversation(wrapperPrompt("", req.tools, false), "Assistant", req.signal);
  let attached = 0;
  const upload = async (f: { name: string; mediaType: string; data: string }) => {
    attached++;
    await client.uploadDocument(id, f, req.signal);
  };

  const fresh = reuse ? req.messages.slice(known!.count) : req.messages;
  let text: string;
  if (reuse || fresh.length === 1) {
    const rendered: string[] = [];
    for (const m of fresh) rendered.push(await renderMessage(m, upload));
    text = rendered.join("\n\n");
  } else {
    // A new MAIA conversation for a conversation that already went on: its history in short in the first message.
    const history: string[] = [];
    for (const m of fresh.slice(0, -1)) history.push(`[${m.role === "user" ? "user" : "you (your JSON reply)"}]\n${await renderMessage(m, undefined, HISTORY_RESULT_CHARS)}`);
    text = `The conversation so far:\n\n${history.join("\n\n")}\n\n[user — the message to answer now]\n${await renderMessage(fresh.at(-1)!, upload)}`;
  }
  // A message of the user (not only tool results), or the instructions sent long ago: given again.
  const userTurn = fresh.some((m) => m.role === "user" && m.content.some((b) => b.type === "text"));
  const again = reuse && (userTurn || known!.since.sends >= AGAIN_AFTER.sends || known!.since.chars >= AGAIN_AFTER.chars);
  if (!reuse) text = `<application_instructions>\n${wrapperPrompt(req.system, req.tools)}\n</application_instructions>\n\n${text}`;
  else if (again) text = `<application_instructions>\nStill in force (repeated so you keep them in view):\n\n${wrapperPrompt(req.system, req.tools)}\n</application_instructions>\n\n${text}`;
  text += `\n\n${REMINDER(req.tools)}`;

  const usage = { input: 0, output: 0 };
  let sent = 0;
  const ask = async (message: string) => {
    sent += message.length;
    const a = await client.send(id, message, { model: req.model, signal: req.signal });
    sent += a.text.length;
    usage.input += a.usage?.input ?? 0;
    usage.output += a.usage?.output ?? 0;
    return a;
  };
  let a = await ask(text);
  let parsed = parseReply(a.text, req.tools);
  if (!parsed && a.text.trim()) {
    a = await ask(REPAIR(req.tools.length > 0, looksLikeCall(a.text)));
    parsed = parseReply(a.text, req.tools);
  }
  // MAIA making a file itself (its own feature, out of the app's reach): asked once to use the tools.
  if (req.tools.length && !parsed?.calls.length && NATIVE_FILE.test(parsed?.answer ?? a.text)) {
    a = await ask(NATIVE_FIX(req.tools));
    parsed = parseReply(a.text, req.tools);
  }
  if (parsed?.answer) parsed.answer = parsed.answer.replace(FOOTER, "");
  // Still not the format: the reply is taken as the answer itself — unless it is a tool call, never shown as one.
  if (!parsed) parsed = { answer: looksLikeCall(a.text) ? UNREADABLE_CALL : a.text.replace(FOOTER, "").trim(), calls: [] };

  const content: Block[] = [];
  const answer = parsed.answer?.trim();
  if (answer) {
    content.push({ type: "text", text: answer });
    req.onText?.(answer);
  }
  // An unknown tool name still goes to the app, whose answer ("No tool …") gives the model the right names.
  for (const c of parsed.calls) content.push({ type: "tool_call", id: `call_${crypto.randomUUID().slice(0, 12)}`, name: c.name, args: c.args });
  const message: Message = { role: "assistant", content };
  if (req.sessionKey) {
    const chars = sent + attached * ATTACHMENT_CHARS;
    const since = reuse && !again ? { sends: known!.since.sends + 1, chars: known!.since.chars + chars } : { sends: 1, chars };
    sessions.set(req.sessionKey, { id, key, count: req.messages.length + 1, hash: hashOf([...req.messages, message]), chars: (reuse ? known!.chars : 0) + chars, since });
  }
  return { message, usage, valid: a.valid, model: a.model };
}

/* ------------------------------ App provider ------------------------------- */

const INVALID_EMPTY = "MAIA returned an empty answer marked invalid. This usually means its conversation became too long (big tool results or documents): start a new conversation, or ask for one thing at a time.";

/** The app's provider (Settings › AI › MAIA web): `credentials` read at each call (tokens change every ~30 min). */
export function maiaWebChat(credentials: () => MaiaWebCredentials | undefined | Promise<MaiaWebCredentials | undefined>, conversationId: () => string, fetcher?: typeof fetch): ChatProvider {
  return {
    id: "maia-web",
    async complete(req: CompleteRequest): Promise<CompleteResult> {
      const creds = await credentials();
      if (!creds) throw new AuthError("MAIA web needs its tokens: paste VITE_MAIA_BEARER and VITE_MAIA_TOKENID in Settings › AI.");
      if (creds.expiresAt && creds.expiresAt < Date.now()) throw new AuthError(`The MAIA tokens expired at ${new Date(creds.expiresAt).toLocaleTimeString()}: paste the new ones in Settings › AI.`);
      const r = await completeWithTools(new MaiaWebClient(creds, fetcher), { system: req.system, messages: req.messages, tools: req.tools, model: req.model, signal: req.signal, onText: req.onText, sessionKey: conversationId() });
      const calls = r.message.content.some((b) => b.type === "tool_call");
      const said = r.message.content.some((b) => b.type === "text" && b.text.trim());
      // Marked invalid with nothing said: MAIA failed to answer (most often its conversation got too long), not a refusal.
      if (!r.valid && !calls && !said) throw new Error(INVALID_EMPTY);
      return { message: r.message, stop: !r.valid && !calls ? "refusal" : calls ? "tool_use" : "end", usage: r.usage };
    },
  };
}

/* ------------------------- OpenAI-style chat completions ------------------------- */

type OaiPart = { type: string; text?: string; image_url?: { url: string } | string; file?: { filename?: string; file_data?: string } };
type OaiMessage = { role: "system" | "developer" | "user" | "assistant" | "tool"; content?: string | OaiPart[] | null; tool_calls?: { id: string; function: { name: string; arguments: string } }[]; tool_call_id?: string; name?: string };
export type ChatCompletionsRequest = { model?: string; messages: OaiMessage[]; tools?: { type?: string; function: { name: string; description?: string; parameters?: Record<string, unknown> } }[]; user?: string };

const dataUrl = (url: string) => url.match(/^data:([^;,]+)(?:;[^,]*)?;base64,(.*)$/s);

function partsOf(content: OaiMessage["content"]): AnyBlock[] {
  if (!content) return [];
  if (typeof content === "string") return [{ type: "text", text: content }];
  return content.flatMap((p): AnyBlock[] => {
    if (p.type === "text" && p.text) return [{ type: "text", text: p.text }];
    const url = typeof p.image_url === "string" ? p.image_url : p.image_url?.url;
    const img = url && dataUrl(url);
    if (img) return [{ type: "image", mediaType: img[1], data: img[2] }];
    if (url) return [{ type: "text", text: `[Picture: ${url}]` }];
    const file = p.file?.file_data && dataUrl(p.file.file_data);
    if (file) return [{ type: "file", name: p.file!.filename ?? `file.${extOf(file[1])}`, mediaType: file[1], data: file[2] }];
    return [];
  });
}

/** An OpenAI-style call (`messages`, `tools`, images and files as data URLs) answered by MAIA web. */
export async function chatCompletions(creds: MaiaWebCredentials, body: ChatCompletionsRequest, opts: { signal?: AbortSignal; fetcher?: typeof fetch } = {}) {
  const system = body.messages.filter((m) => m.role === "system" || m.role === "developer").map((m) => partsOf(m.content).map((b) => (b.type === "text" ? b.text : "")).join("\n")).join("\n\n");
  const names = new Map<string, string>();
  const messages: AnyMessage[] = [];
  for (const m of body.messages) {
    if (m.role === "assistant") {
      const content: AnyBlock[] = partsOf(m.content);
      for (const c of m.tool_calls ?? []) {
        names.set(c.id, c.function.name);
        content.push({ type: "tool_call", id: c.id, name: c.function.name, args: (safeJson(c.function.arguments) as Record<string, unknown>) ?? {} });
      }
      messages.push({ role: "assistant", content });
    } else if (m.role === "tool") {
      const result: AnyBlock = { type: "tool_result", id: m.tool_call_id ?? "", name: m.name ?? names.get(m.tool_call_id ?? "") ?? "tool", content: partsOf(m.content).filter((b): b is Extract<Block, { type: "text" | "image" }> => b.type === "text" || b.type === "image") };
      const last = messages.at(-1);
      // Results of the same step together, as one user message.
      if (last?.role === "user" && last.content.every((b) => b.type === "tool_result")) last.content.push(result);
      else messages.push({ role: "user", content: [result] });
    } else if (m.role === "user") messages.push({ role: "user", content: partsOf(m.content) });
  }
  const tools: ToolSpec[] = (body.tools ?? []).map((t) => ({ name: t.function.name, description: t.function.description ?? "", schema: t.function.parameters ?? { type: "object", properties: {} } }));
  const r = await completeWithTools(new MaiaWebClient(creds, opts.fetcher), { system, messages, tools, model: body.model, signal: opts.signal, sessionKey: body.user ? `oai:${body.user}` : undefined });
  const calls = r.message.content.filter((b): b is Extract<Block, { type: "tool_call" }> => b.type === "tool_call");
  const text = r.message.content.filter((b) => b.type === "text").map((b) => (b as { text: string }).text).join("\n");
  return {
    id: `chatcmpl-${crypto.randomUUID()}`,
    object: "chat.completion",
    created: Math.floor(Date.now() / 1000),
    model: r.model ?? body.model ?? "auto",
    choices: [{
      index: 0,
      message: { role: "assistant", content: text || null, ...(calls.length ? { tool_calls: calls.map((c) => ({ id: c.id, type: "function", function: { name: c.name, arguments: JSON.stringify(c.args) } })) } : {}) },
      finish_reason: calls.length ? "tool_calls" : r.valid ? "stop" : "content_filter",
    }],
    usage: r.usage ? { prompt_tokens: r.usage.input, completion_tokens: r.usage.output, total_tokens: r.usage.input + r.usage.output } : undefined,
  };
}
