/**
 * The command line of a sandbox (its scripts/hub.ts imports this one): the app's tools from a terminal or a script. It
 * asks the app when it runs (its headless browser and caches are then warm), else runs the tool itself (hub-local.ts).
 * Nothing of the server is imported here: it starts at once.
 */
import { readFileSync, realpathSync } from "node:fs";
import { join, resolve } from "node:path";
import type { HubLine, HubRequest } from "../server/sandbox/call";

const REPO = realpathSync.native(join(import.meta.dir, ".."));
/** What a terminal's agent can read at once: the rest is in the log. */
const MAX = 30_000;
/** The app is on this computer: a company proxy set in the environment is not for it. */
for (const k of ["NO_PROXY", "no_proxy"]) process.env[k] = [process.env[k], "127.0.0.1"].filter(Boolean).join(",");
type Result = Extract<HubLine, { type: "result" }>;

/** The address of the running app of these sources (bun dev: its API's port; bun run start: its only one). */
async function app(): Promise<string | undefined> {
  if (process.env.HUB_LOCAL) return undefined;
  const ports = [...new Set([process.env.PORT, "3301", "3300"].filter((p): p is string => !!p))];
  const found = await Promise.all(ports.map(async (p) => {
    const at = `http://127.0.0.1:${p}`;
    const r = await fetch(`${at}/api/sandbox/hello`, { signal: AbortSignal.timeout(1500) }).then((x) => (x.ok ? (x.json() as Promise<{ app?: string }>) : undefined)).catch(() => undefined);
    return r?.app && realpathSync.native(r.app) === REPO ? at : undefined;
  }));
  return found.find(Boolean);
}

async function send(req: HubRequest, onStatus: (s: string) => void): Promise<Result> {
  const at = await app();
  let stream: ReadableStream<Uint8Array>;
  let child: ReturnType<typeof Bun.spawn> | undefined;
  if (at) {
    const r = await fetch(`${at}/api/sandbox/run`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(req), ...{ timeout: false } });
    if (!r.ok || !r.body) throw new Error(`The app refused: ${(await r.text()).slice(0, 300)}`);
    stream = r.body;
  } else {
    const p = Bun.spawn([process.execPath, "scripts/with-ca.ts", process.execPath, "scripts/hub-local.ts"], { cwd: REPO, stdin: new Blob([JSON.stringify(req)]), stdout: "pipe", stderr: "inherit", windowsHide: true });
    child = p;
    stream = p.stdout;
  }
  let rest = "";
  let result: Result | undefined;
  const decoder = new TextDecoder();
  const take = (line: string) => {
    // What the server's own code prints is not for the agent.
    if (!line.startsWith('{"type":"')) return;
    const l = JSON.parse(line) as HubLine;
    if (l.type === "status") onStatus(l.label);
    else if (l.type === "result") result = l;
  };
  for await (const chunk of stream) {
    const lines = (rest + decoder.decode(chunk, { stream: true })).split("\n");
    rest = lines.pop()!;
    lines.forEach(take);
  }
  if (rest) take(rest);
  await child?.exited;
  if (!result) throw new Error("The app stopped before the end of this call.");
  return result;
}

/** `--name value`, `--name=value`, `--name` (true), `--name_file path` (its text), a name given twice (a list). */
export function parseFlags(argv: string[], read = (path: string) => readFileSync(resolve(path), "utf8").replace(/^\uFEFF/, "")) {
  const flags: NonNullable<HubRequest["flags"]> = {};
  let args: Record<string, unknown> | undefined;
  let yes = false;
  for (let i = 0; i < argv.length; i++) {
    const m = argv[i].match(/^--([\w-]+)(?:=([\s\S]*))?$/);
    if (!m) throw new Error(`"${argv[i]}" is not an option: arguments are --name value.`);
    let name = m[1].replace(/-/g, "_");
    if (name === "yes") {
      yes = true;
      continue;
    }
    // A negative number is a value, not an option.
    let value = (m[2] as string | undefined) ?? (argv[i + 1] !== undefined && !/^--[a-z]/i.test(argv[i + 1]) ? argv[++i] : (true as const));
    if (name.endsWith("_file")) {
      if (value === true) throw new Error(`--${name} takes a path.`);
      value = read(value);
      name = name.slice(0, -5);
      if (name === "args") {
        args = JSON.parse(value) as Record<string, unknown>;
        continue;
      }
    }
    const before = flags[name];
    flags[name] = before === undefined ? value : ([...[before].flat(), value].filter((v): v is string => typeof v === "string"));
  }
  return { flags, args, yes };
}

/** The command and the function of a sandbox's folder. */
export function connect(at: string) {
  const folder = realpathSync.native(at);
  return {
    /** `yes`: the user agreed to it. */
    async hub(tool: string, args: Record<string, unknown> = {}, o: { yes?: boolean } = {}): Promise<{ text: string; pictures: string[]; log?: string }> {
      const r = await send({ folder, op: "call", tool, args, yes: o.yes }, () => undefined);
      if (r.isError) throw new Error(r.text);
      return { text: r.text, pictures: r.pictures, log: r.log };
    },
    async main(argv: string[]) {
      const [command = "tools", ...rest] = argv;
      try {
        const op = command === "tools" || command === "sync" ? command : command === "help" || command === "--help" || rest.includes("--help") ? (command !== "help" && command !== "--help" ? "help" : rest[0] ? "help" : "tools") : "call";
        const r = await send(op === "call" ? { folder, op, tool: command, ...parseFlags(rest) } : { folder, op, tool: command === "help" || command === "--help" ? rest[0] : command }, (s) => console.error(`… ${s}`));
        const text = r.text.length > MAX ? `${r.text.slice(0, MAX)}\n…[cut at ${MAX} characters: the whole result is in ${r.log}]` : r.text;
        const more = [...r.pictures.map((p) => `Picture: ${p} (open it to see it)`), ...(r.log && !r.isError ? [`Log: ${r.log}`] : [])];
        (r.isError ? console.error : console.log)([r.isError ? `Error: ${text}` : text, ...more].join("\n"));
        process.exitCode = r.isError ? 1 : 0;
      } catch (e) {
        console.error(`Error: ${e instanceof Error ? e.message : e}`);
        process.exitCode = 1;
      }
    },
  };
}
