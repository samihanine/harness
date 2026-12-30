/**
 * The app's tools for a sandbox's command line (scripts/hub.ts): the same code, rights and checks as in the chat, as the
 * signed-in user. Each call is kept in logs/, its pictures in output/pictures/. The app serves them when it runs
 * (/api/sandbox/run, server/main.ts); scripts/hub-local.ts otherwise.
 */
import { existsSync, realpathSync } from "node:fs";
import { mkdir, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { callTool, describeError, schemaOf } from "../agent/call";
import { screenAgent } from "../agent/screens";
import { asUser, row, rows } from "../db";
import { withAccess } from "../library/access";
import type { ProjectRow } from "../projects";
import { NATIVE_TOOLS } from "@/tools/files/files";
import { LIBRARY_TOOLS } from "@/tools/library/library";
import type { ConversationState, Tool, ToolContext } from "@/tools/tool";
import { syncDocumentation } from "./documentation";
import { isSandbox } from "./memory";

/** What the command line asks. `flags`: the options as typed; `args`: whole arguments (a script's, a JSON file's). */
export type HubRequest = { folder: string; op: "tools" | "help" | "sync" | "call"; tool?: string; flags?: Record<string, string | string[] | true>; args?: Record<string, unknown>; yes?: boolean };
export type HubLine = { type: "status"; label: string } | { type: "result"; text: string; isError: boolean; pictures: string[]; log?: string };

/** What needs the app's screen, or what an agent does with its own tools. */
const NOT_HERE = new Set(["ask_user", "open_tab", "close_tabs", "get_report_view", "set_report_view", ...NATIVE_TOOLS]);
export const sandboxTools = (userId: number): Tool[] => [...screenAgent("chat").tools({ conversationId: "sandbox", userId, scope: {} }).filter((t) => !NOT_HERE.has(t.name)), ...LIBRARY_TOOLS];

/** The tools as a list: a name and what it does in short. */
export const toolList = (tools: Tool[]) =>
  tools.map((t) => {
    const first = t.description.split(/(?<=[.:])\s/)[0].slice(0, 220).replace(/[:.]$/, "");
    // Cut in the middle of a parenthesis: without it.
    return `- ${t.name}: ${first.lastIndexOf("(") > first.lastIndexOf(")") ? first.slice(0, first.lastIndexOf("(")).trim() : first}.`;
  }).join("\n");

type Schema = Record<string, any>;
const typeOf = (s: Schema): string => [s.type ?? (s.enum ? "enum" : s.anyOf ? "any of" : "any")].flat().join(" or ") + (s.type === "array" ? ` of ${typeOf(s.items ?? {})}` : "");
const helpText = (t: Tool) => {
  const s = schemaOf(t) as Schema;
  const lines = Object.entries((s.properties ?? {}) as Record<string, Schema>).map(([name, p]) => {
    const deep = p.items?.properties ?? p.properties;
    return `  --${name} <${p.enum ? p.enum.join("|") : typeOf(p)}>${s.required?.includes(name) ? " (needed)" : ""}${p.description ? ` ${p.description}` : ""}${deep ? `\n      as JSON: ${JSON.stringify(p.items ?? p).slice(0, 1500)}` : ""}`;
  });
  return `${t.name}: ${t.description}\n\n${lines.join("\n") || "  (no argument)"}`;
};

/** Options typed on a command line as a tool's arguments, by its schema. */
export function argsOf(flags: NonNullable<HubRequest["flags"]>, schema: Schema): Record<string, unknown> {
  const value = (v: string | true, s: Schema): unknown => {
    if (v === true) return true;
    const types = [s.type ?? (s.anyOf as Schema[] | undefined)?.map((x) => x.type)].flat();
    const t = v.trim();
    if (types.includes("boolean") && /^(true|false)$/i.test(t)) return /^true$/i.test(t);
    if ((types.includes("number") || types.includes("integer")) && t && !Number.isNaN(Number(t))) return Number(t);
    if (types.includes("string") && !(s.anyOf && /^[[{]/.test(t))) return v;
    if (/^[[{"]/.test(t) || !s.type) {
      try {
        return JSON.parse(t);
      } catch (e) {
        if (/^[[{]/.test(t) && !types.includes("string")) throw new Error(`This is not JSON (${e instanceof Error ? e.message : e}): put it in a file and give --<name>_file.`);
      }
    }
    return v;
  };
  return Object.fromEntries(Object.entries(flags).map(([name, given]) => {
    const s = (schema.properties?.[name] ?? {}) as Schema;
    if (s.type !== "array") return [name, value(Array.isArray(given) ? given.at(-1)! : given, s)];
    if (!Array.isArray(given) && typeof given === "string" && /^\s*\[/.test(given)) return [name, value(given, s)];
    return [name, [given].flat().map((v) => value(v, s.items ?? {}))];
  }));
}

const two = (n: number, l = 2) => String(n).padStart(l, "0");
/** The local day and time, as the names of the logs. */
const stamp = (d = new Date()) => ({ day: `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`, time: `${two(d.getHours())}${two(d.getMinutes())}${two(d.getSeconds())}-${two(d.getMilliseconds(), 3)}` });

/** Keeps a tool call in the sandbox's logs/ (its path); the app's own calls in a sandbox too. */
export async function logCall(folder: string, call: { by: "app" | "command"; tool: string; args: unknown; ms: number; ok: boolean; result: string; pictures?: string[] }) {
  const { day, time } = stamp();
  const path = `logs/${day}/${time}-${call.tool.replace(/[^\w-]/g, "_").slice(0, 60)}.json`;
  await mkdir(join(folder, "logs", day), { recursive: true });
  await writeFile(join(folder, path), JSON.stringify({ at: new Date().toISOString(), ...call }, null, 2));
  return path;
}

/** The project of a sandbox's folder. */
export function sandboxProject(folder: string): ProjectRow {
  const path = existsSync(folder) ? realpathSync.native(folder) : folder;
  const p = isSandbox(path) ? row<ProjectRow>("SELECT * FROM project WHERE path = ? AND kind = 'project' ORDER BY id DESC LIMIT 1", path) : undefined;
  if (!p) throw new Error(`${folder} is not a sandbox of this app: in the app's folder, run bun run sandbox "${folder}".`);
  return p;
}

const states = new Map<number, ConversationState>();

/** Answers one request of the command line; `emit`: what goes on, then the result. */
export async function hubRun(req: HubRequest, emit: (l: HubLine) => void, signal: AbortSignal): Promise<void> {
  const say = (text: string, isError = false) => emit({ type: "result", text, isError, pictures: [] });
  try {
    const project = sandboxProject(req.folder);
    await asUser(project.owner_id, async () => {
      const tools = sandboxTools(project.owner_id);
      if (req.op === "tools") return say(`${toolList(tools)}\n\nA tool's arguments: bun scripts/hub.ts help <tool>`);
      if (req.op === "sync") return say(`documentation/ is up to date (${await syncDocumentation(project, true)} items written).`);
      const t = tools.find((x) => x.name === req.tool);
      if (!t) return say(`No tool "${req.tool}". Tools: ${tools.map((x) => x.name).join(", ")}.`, true);
      if (req.op === "help") return say(helpText(t));
      const started = Date.now();
      let args: Record<string, unknown> = {};
      const state = states.get(project.id) ?? { id: `sandbox-${project.id}`, screen: "chat" as const, scratch: {} };
      states.set(project.id, state);
      const ctx: ToolContext = {
        userId: project.owner_id, scope: { viewer: { tabs: [] } }, project, signal, conversation: state,
        writable: screenAgent("chat").writable({ conversationId: state.id, userId: project.owner_id, scope: {} }),
        browser: () => Promise.reject(new Error("There is no screen here: this works in the app only.")),
        approve: async (a) => {
          if (!req.yes) throw new Error(`The user must agree first: ${a.title}${a.detail ? `\n${a.detail}` : ""}\nAsk them. Only when they agree, run the same command again with --yes.`);
        },
        effect: () => undefined,
        status: (label) => emit({ type: "status", label }),
      };
      const called = await (async () => {
        try {
          const unknown = Object.keys({ ...req.flags, ...req.args }).filter((k) => !(k in t.args.shape));
          if (unknown.length) throw new Error(`${t.name} has no ${unknown.map((k) => `--${k}`).join(", ")}. Its arguments: ${Object.keys(t.args.shape).map((k) => `--${k}`).join(", ") || "none"}.`);
          args = { ...argsOf(req.flags ?? {}, schemaOf(t)), ...req.args };
        } catch (e) {
          return { text: describeError(e), images: [], isError: true };
        }
        return callTool([t], t.name, args, ctx, (fn) => withAccess(project, fn));
      })();
      const pictures: string[] = [];
      const { day, time } = stamp();
      for (const [i, p] of called.images.entries()) {
        const path = `output/pictures/${day}-${time}-${t.name}${called.images.length > 1 ? `-${i + 1}` : ""}.${p.mediaType.split("/")[1]?.replace("jpeg", "jpg") ?? "png"}`;
        await mkdir(join(project.path, "output", "pictures"), { recursive: true });
        await writeFile(join(project.path, path), Buffer.from(p.data, "base64"));
        pictures.push(path);
      }
      const log = await logCall(project.path, { by: "command", tool: t.name, args, ms: Date.now() - started, ok: !called.isError, result: called.text, ...(pictures.length ? { pictures } : {}) }).catch(() => undefined);
      // What it changed in the Library is in documentation/ when it ends.
      await syncDocumentation(project).catch(() => 0);
      emit({ type: "result", text: called.text, isError: called.isError, pictures, log });
    });
  } catch (e) {
    say(describeError(e), true);
  }
}

/** While the app runs, the sandboxes' documentation follows the Library. */
export function followSandboxes(every = 20_000) {
  let busy = false;
  const all = async () => {
    if (busy) return;
    busy = true;
    for (const p of rows<ProjectRow>("SELECT * FROM project WHERE kind = 'project'")) if (isSandbox(p.path)) await asUser(p.owner_id, () => syncDocumentation(p)).catch((e) => console.error(`Sandbox ${p.path}: ${describeError(e)}`));
    busy = false;
  };
  void all();
  return setInterval(() => void all(), every);
}

/** The route of the command line: one JSON line at a time (a long call says it is alive). Only on this computer. */
export async function sandboxApi(req: Request, url: URL): Promise<Response> {
  if (!["127.0.0.1", "localhost", "::1"].includes(process.env.HOST ?? "127.0.0.1")) return Response.json({ error: "Only when the app runs on this computer." }, { status: 403 });
  // `app`: the command line checks it talks to the app of its own sources.
  if (url.pathname === "/api/sandbox/hello") return Response.json({ app: join(import.meta.dir, "..", "..") });
  if (url.pathname !== "/api/sandbox/run" || req.method !== "POST") return Response.json({ error: "Not found" }, { status: 404 });
  // A page of another site cannot send this type without being refused first.
  if (!/^application\/json/i.test(req.headers.get("content-type") ?? "")) return Response.json({ error: "JSON only" }, { status: 415 });
  const body = (await req.json()) as HubRequest;
  const abort = new AbortController();
  const encoder = new TextEncoder();
  let alive: ReturnType<typeof setInterval>;
  const stream = new ReadableStream({
    start(c) {
      const send = (l: HubLine | { type: "alive" }) => {
        try {
          c.enqueue(encoder.encode(`${JSON.stringify(l)}\n`));
        } catch {
          // The command was stopped.
        }
      };
      alive = setInterval(() => send({ type: "alive" }), 15_000);
      void hubRun(body, send, abort.signal).finally(() => {
        clearInterval(alive);
        try {
          c.close();
        } catch {
          // Closed by the other side.
        }
      });
    },
    cancel() {
      clearInterval(alive);
      abort.abort();
    },
  });
  return new Response(stream, { headers: { "Content-Type": "application/x-ndjson", "Cache-Control": "no-store" } });
}
