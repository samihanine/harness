/**
 * Claude Code as the model (Claude Agent SDK), which runs its own loop. In the app's chat it works in the project's
 * folder with all its own abilities — reading and editing files, commands and scripts (Python, Node…), subagents, web —
 * next to the app's tools, given as an in-process MCP server. What it does alone: read and edit inside the folder. What
 * the user agrees to first: a command (unless Settings › AI allows scripts), anything outside the folder. Every change
 * its tools make is kept as a version (the hooks around them), so that undo works the same whoever changed the file.
 * In a Teams chat it only has the app's tools. No settings, hooks, plugins or CLAUDE.md of the machine are read; the
 * connection is explicit: the gateway address, its headers and the key helper (the Okta script of Claude Maison), or an
 * API key; Zscaler certificates when present. A conversation goes on from its session id, kept in its row.
 */
import { createSdkMcpServer, query, tool as sdkTool, type CanUseTool, type HookInput, type Options, type SDKUserMessage } from "@anthropic-ai/claude-agent-sdk";
import { existsSync, mkdirSync } from "node:fs";
import { homedir } from "node:os";
import { isAbsolute, join, resolve } from "node:path";
import type { Approval, ChatEvent } from "@shared/types";
import type { Tool, ToolOutput } from "@/tools/tool";
import { checkDocument } from "@/tools/files/common";
import { DATA_DIR } from "../settings";
import { inside, relativePath, resolvePath, type ProjectRow } from "../projects";
import { cleanEnv } from "../projects/system";
import { beginChange, endChange, type Tracking } from "../projects/versions";
import type { Message } from "./types";

type Config = { baseUrl: string; headers: string; keyHelper: string; key: string };

const CERT_DIR = join(homedir(), ".zscaler-certificates");
const certificate = (envValue: string | undefined, file: string) => envValue ?? (existsSync(join(CERT_DIR, file)) ? join(CERT_DIR, file).replaceAll("\\", "/") : undefined);

/** The sub-process environment: none of the app's secrets (its commands would see them), the strict necessary given. */
function claudeEnv(c: Config, model: string) {
  const rootCa = certificate(process.env.NODE_EXTRA_CA_CERTS, "zscaler-root-ca.pem");
  const bundle = certificate(process.env.SSL_CERT_FILE, "ca-bundle-with-zscaler.pem");
  return {
    ...cleanEnv(),
    ...(c.baseUrl ? { ANTHROPIC_BASE_URL: c.baseUrl } : {}),
    ...(c.headers ? { ANTHROPIC_CUSTOM_HEADERS: c.headers } : {}),
    ...(c.key ? { ANTHROPIC_API_KEY: c.key } : !c.keyHelper && (process.env.ANTHROPIC_API_KEY || process.env.CLAUDE_API_KEY) ? { ANTHROPIC_API_KEY: process.env.ANTHROPIC_API_KEY ?? process.env.CLAUDE_API_KEY } : {}),
    ANTHROPIC_MODEL: model,
    ...(rootCa ? { NODE_EXTRA_CA_CERTS: rootCa } : {}),
    ...(bundle ? { SSL_CERT_FILE: bundle } : {}),
    CLAUDE_CODE_DISABLE_EXPERIMENTAL_BETAS: "1",
    CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC: "1",
    // A command left running would change files after the turn, out of the versions.
    CLAUDE_CODE_DISABLE_BACKGROUND_TASKS: "1",
    CLAUDE_CONFIG_DIR: join(DATA_DIR, "claude-code"),
  };
}

/** The key helper as Claude Code runs it: the script through bash (Git for Windows' bash on Windows). */
function keyHelper(script: string) {
  if (!script) return undefined;
  const bash =
    Bun.which("bash") ?? [join(homedir(), "AppData", "Local", "Programs", "Git", "bin", "bash.exe"), "C:\\Program Files\\Git\\bin\\bash.exe"].find((p) => existsSync(p)) ?? "bash";
  return `"${bash.replaceAll("\\", "/")}" "${script.replaceAll("\\", "/")}"`;
}

const toMcp = (o: ToolOutput, isError: boolean) => ({
  isError,
  content: typeof o === "string" ? [{ type: "text" as const, text: o || "(done)" }] : [{ type: "text" as const, text: o.text || "(done)" }, ...(o.images ?? []).map((i) => ({ type: "image" as const, data: i.data, mimeType: i.mediaType }))],
});

/** Its tools that make no sense here: the app has its own questions, tabs and schedule. */
const NOT_HERE = ["AskUserQuestion", "EnterPlanMode", "ExitPlanMode", "EnterWorktree", "ExitWorktree", "CronCreate", "CronDelete", "CronList", "Skill", "SlashCommand"];
const COMMANDS = new Set(["Bash", "PowerShell"]);
/** All that runs a command, or follows one. */
const SHELL = [...COMMANDS, "BashOutput", "KillShell", "KillBash", "Monitor"];
const EDITS = new Set(["Write", "Edit", "MultiEdit", "NotebookEdit"]);
/** A command that removes files: asked even when scripts run without asking. */
const REMOVES = /(^|[\s;&|(`])(rm|rmdir|unlink|shred|del|erase|rd|ri|remove-item)\b|\bfind\b.*-delete|\bgit\s+(clean|reset|checkout)\b/i;
const pathOf = (input: unknown) => {
  const i = (input ?? {}) as Record<string, unknown>;
  const p = i.file_path ?? i.notebook_path ?? i.path;
  return typeof p === "string" ? p : undefined;
};

type Run = {
  system: string;
  tools: Tool[];
  runTool: (name: string, args: Record<string, unknown>, id: string) => Promise<{ output: ToolOutput; isError: boolean }>;
  emit: (e: ChatEvent) => void;
  signal: AbortSignal;
  /** With its own tools, in the project's folder. */
  native?: boolean;
  project?: ProjectRow;
  /** Terminal commands allowed in this project (its settings): without them, the shell's tools are not there. */
  commands?: boolean;
  conversationId?: string;
  approve?: (a: Approval) => Promise<void>;
  model: string;
  effort: "low" | "medium" | "high";
  maxSteps: number;
  config: Config;
  user: Message;
  session?: string | null;
  /** The conversation so far, given when the session cannot be resumed. */
  earlier?: string;
  onSession?: (id: string) => void;
};

export async function runClaudeCode(o: Run): Promise<void> {
  let started = false;
  try {
    await runSession(o, () => (started = true));
  } catch (e) {
    // The session is gone (another computer, cleaned): the conversation starts again from its messages.
    if (!o.session || started || o.signal.aborted) throw e;
    const [first, ...rest] = o.user.content;
    const content = o.earlier && first?.type === "text" ? [{ ...first, text: `<note>\n${o.earlier}\n</note>\n\n${first.text}` }, ...rest] : o.user.content;
    await runSession({ ...o, session: null, user: { ...o.user, content } }, () => undefined);
  }
}

async function runSession(o: Run, onStart: () => void) {
  const project = o.native ? o.project : undefined;
  const server = createSdkMcpServer({
    name: "hub",
    version: "4.0.0",
    tools: o.tools.map((t): any =>
      sdkTool(t.name, t.description, t.args.shape as never, async (args: Record<string, unknown>) => {
        const r = await o.runTool(t.name, args, crypto.randomUUID());
        return toMcp(r.output, r.isError);
      }),
    ),
  });
  const abort = new AbortController();
  const onAbort = () => abort.abort();
  o.signal.addEventListener("abort", onAbort, { once: true });
  if (o.signal.aborted) abort.abort();

  // The message, then the input kept open until the answer is complete (the user's agreements and the app's tools use it).
  let done = () => {};
  const finished = new Promise<void>((r) => (done = r));
  const content = o.user.content.map((b) => (b.type === "image" ? { type: "image", source: { type: "base64", media_type: b.mediaType, data: b.data } } : { type: "text", text: (b as { text: string }).text }));
  async function* prompt(): AsyncGenerator<SDKUserMessage> {
    yield { type: "user", message: { role: "user", content: content as never }, parent_tool_use_id: null } as SDKUserMessage;
    await finished;
  }

  const abs = (p: string) => (isAbsolute(p) ? resolve(p) : resolve(project!.path, p));
  const inProject = (p: string) => {
    try {
      return inside(project!.path, resolvePath(project!, relativePath(project!, abs(p))));
    } catch {
      return false;
    }
  };
  const canUseTool: CanUseTool = async (name, input, info) => {
    const allow = { behavior: "allow" as const, updatedInput: input };
    if (name.startsWith("mcp__hub__")) return allow;
    if (!project || !o.approve) return { behavior: "deny", message: `Tool not allowed: ${name}` };
    const path = info.blockedPath ?? pathOf(input);
    if (EDITS.has(name) && path && inProject(path)) return allow;
    try {
      if (SHELL.includes(name) && !o.commands) throw new Error("Terminal commands are off in this project (Project settings › Terminal commands).");
      if (COMMANDS.has(name)) {
        const command = String(input.command ?? "");
        const outside = info.blockedPath && !inProject(info.blockedPath);
        // Removing files, or leaving the folder, is asked whatever the setting.
        const kind = REMOVES.test(command) ? "delete" : outside ? "action" : "script";
        await o.approve({ kind, title: String(input.description ?? "") || "Run a command", detail: command, language: name === "PowerShell" ? "powershell" : "bash" });
      } else if (!["WebSearch", "Agent", "Task", "TodoWrite"].includes(name))
        await o.approve({ kind: "action", title: info.title ?? `${name}${path ? ` ${path}` : ""}`, detail: JSON.stringify(input, null, 2).slice(0, 4000) });
      return allow;
    } catch (e) {
      return { behavior: "deny", message: e instanceof Error ? e.message : String(e) };
    }
  };

  // Its changes of the project as versions: the files before each of its tools, compared after.
  const tracking = new Map<string, { t: Tracking; label: string; path?: string }>();
  const close = async (id: string) => {
    const x = tracking.get(id);
    if (!x) return [];
    tracking.delete(id);
    const { changed } = await endChange(x.t, { label: x.label, conversationId: o.conversationId });
    if (changed.length) o.emit({ type: "effect", name: "files", data: changed });
    return changed;
  };
  const before = async (h: HookInput) => {
    if (h.hook_event_name !== "PreToolUse" || !project) return {};
    const input = h.tool_input as Record<string, unknown>;
    if (COMMANDS.has(h.tool_name)) tracking.set(h.tool_use_id, { t: await beginChange(project), label: `Command: ${String(input.description ?? input.command ?? "").slice(0, 100)}` });
    else {
      const p = pathOf(input);
      if (!p || !inProject(p)) return {};
      const path = relativePath(project, abs(p));
      tracking.set(h.tool_use_id, { t: await beginChange(project, [path]), label: `${h.tool_name === "Write" ? "Write" : "Edit"} ${path}`, path });
    }
    return {};
  };
  const after = async (h: HookInput) => {
    if (h.hook_event_name !== "PostToolUse" && h.hook_event_name !== "PostToolUseFailure") return {};
    const changed = await close(h.tool_use_id);
    // A document of the app is checked at once, as with the app's own tools.
    const wrong = project ? (await Promise.all(changed.slice(0, 8).map(async (p) => [p, await checkDocument(project, p)] as const))).filter(([, c]) => c) : [];
    return wrong.length && h.hook_event_name === "PostToolUse" ? { hookSpecificOutput: { hookEventName: "PostToolUse" as const, additionalContext: wrong.map(([p, c]) => `${p}: ${c}`).join("\n") } } : {};
  };
  const matcher = [...COMMANDS, ...EDITS].join("|");

  const helper = keyHelper(o.config.keyHelper);
  // Without a project, an empty working folder of its own (nothing to read there); a missing folder fails the launch.
  const cwd = project?.path ?? join(DATA_DIR, "claude-code", "workspace");
  mkdirSync(cwd, { recursive: true });
  const options: Options = {
    cwd,
    ...(process.env.CLAUDE_CODE_PATH ? { pathToClaudeCodeExecutable: process.env.CLAUDE_CODE_PATH } : {}),
    abortController: abort,
    model: o.model,
    effort: o.effort,
    ...(o.session ? { resume: o.session } : {}),
    env: claudeEnv(o.config, o.model),
    settingSources: [],
    ...(helper ? { settings: { apiKeyHelper: helper } } : {}),
    systemPrompt: project ? { type: "preset", preset: "claude_code", append: o.system } : o.system,
    tools: project ? { type: "preset", preset: "claude_code" } : [],
    ...(project ? { disallowedTools: o.commands ? NOT_HERE : [...NOT_HERE, ...SHELL] } : {}),
    mcpServers: { hub: server },
    strictMcpConfig: true,
    permissionMode: "default",
    canUseTool,
    ...(project ? { hooks: { PreToolUse: [{ matcher, hooks: [before] }], PostToolUse: [{ matcher, hooks: [after] }], PostToolUseFailure: [{ matcher, hooks: [after] }] } } : {}),
    includePartialMessages: true,
    maxTurns: o.maxSteps,
  };

  // Its own tools' steps, shown like the app's.
  const steps = new Map<string, { name: string; args: unknown; at: number }>();
  const q = query({ prompt: prompt(), options });
  try {
    for await (const msg of q as AsyncIterable<any>) {
      if (msg.type === "system" && msg.subtype === "init") o.onSession?.(msg.session_id);
      else if (msg.type === "stream_event") {
        onStart();
        if (!msg.parent_tool_use_id && msg.event?.type === "content_block_delta" && msg.event.delta?.type === "text_delta") o.emit({ type: "text", text: msg.event.delta.text });
      } else if (msg.type === "assistant") {
        for (const b of msg.message?.content ?? []) {
          if (b.type !== "tool_use" || b.name.startsWith("mcp__hub__") || b.name === "TodoWrite") continue;
          steps.set(b.id, { name: b.name, args: b.input, at: Date.now() });
          o.emit({ type: "tool", id: b.id, name: b.name, args: b.input, status: "running" });
        }
      } else if (msg.type === "user" && Array.isArray(msg.message?.content)) {
        for (const b of msg.message.content) {
          const step = b.type === "tool_result" ? steps.get(b.tool_use_id) : undefined;
          if (!step) continue;
          steps.delete(b.tool_use_id);
          const text = typeof b.content === "string" ? b.content : (b.content ?? []).map((c: any) => (c.type === "text" ? c.text : `[${c.type}]`)).join("\n");
          o.emit({ type: "tool", id: b.tool_use_id, name: step.name, args: step.args, status: b.is_error ? "error" : "done", result: text.slice(0, 4000), ms: Date.now() - step.at });
        }
      } else if (msg.type === "result") {
        if (msg.subtype === "error_max_turns") o.emit({ type: "text", text: `\n\n(Stopped after ${o.maxSteps} steps: Settings › AI › maximum steps.)` });
        else if (msg.subtype !== "success") throw new Error((msg.errors ?? [msg.subtype]).join("; "));
        else if (msg.is_error) throw new Error(String(msg.result ?? "Claude Code failed."));
        break;
      }
    }
  } finally {
    done();
    o.signal.removeEventListener("abort", onAbort);
    // A step cut in the middle (stopped, refused) may have changed files too.
    for (const id of [...tracking.keys()]) await close(id).catch(() => undefined);
    q.close?.();
  }
}
