/**
 * A sandbox: a folder outside the app's sources (their CLAUDE.md is not for its agent), opened in VS Code or in a
 * terminal, where an agent has the app's tools through scripts/hub.ts and the Library as files. It is also a project of
 * the app. Its instructions, skills and settings are written by the app and brought up to date with it; a file changed
 * by the user is theirs, and kept.
 */
import { createHash } from "node:crypto";
import { existsSync, realpathSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { MEMORY, sandboxAgents, sandboxSkills } from "@/prompts/sandbox";
import { TABLE_DOCS } from "@/prompts/tables";
import { tableText } from "@/tools/db/sql";
import { screenAgent } from "../agent/screens";
import { currentUserId } from "../db";
import { TABLES } from "../db/sql";
import { createProject, inside, type ProjectRow } from "../projects";
import { sandboxTools, toolList } from "./call";
import { syncDocumentation } from "./documentation";
import { MARK } from "./memory";

export const REPO = realpathSync.native(join(import.meta.dir, "..", ".."));
/** Next to the app's folder. */
export const DEFAULT_FOLDER = join(dirname(REPO), `${basename(REPO)}-sandbox`);

type Mark = { app: string; files: Record<string, string> };
const hash = (s: string) => createHash("sha1").update(s.replace(/\r\n/g, "\n")).digest("hex");
const json = (v: unknown) => `${JSON.stringify(v, null, 2)}\n`;

const HUB = "bun scripts/hub.ts";

/** Every file the app writes in a sandbox (`once`: only when it is not there). */
function template(userId: number): Record<string, { text: string; once?: boolean }> {
  const tables = screenAgent("chat").tables.filter((t) => TABLES[t] && TABLE_DOCS[t]).map(tableText).join("\n\n");
  const folder = (text: string) => ({ text: `${text}\n`, once: true });
  return {
    "AGENTS.md": { text: sandboxAgents(toolList(sandboxTools(userId))) },
    // Claude Code reads CLAUDE.md, Copilot AGENTS.md: one text for both.
    "CLAUDE.md": { text: "@AGENTS.md\n" },
    ...Object.fromEntries(sandboxSkills(tables).map((s) => [`.claude/skills/${s.name}/SKILL.md`, { text: `---\nname: ${s.name}\ndescription: ${JSON.stringify(s.description)}\n---\n\n${s.text.trim()}\n` }])),
    ".claude/settings.json": { text: json({ permissions: { allow: [`Bash(${HUB} *)`], ask: [`Bash(${HUB} * --yes*)`], deny: ["Edit(/documentation/**)", "Edit(/logs/**)"] } }) },
    ".vscode/settings.json": {
      text: json({
        "chat.useAgentsMdFile": true,
        "chat.tools.terminal.autoApprove": { "/^bun scripts[\\\\/]hub\\.ts\\b/": true, "/--yes\\b/": { approve: false, matchCommandLine: true } },
        "files.readonlyInclude": { "documentation/**": true, "logs/**": true },
      }),
    },
    "scripts/hub.ts": {
      text: `/** The app's tools from this folder: \`${HUB} tools\`. In a script of yours: import { hub } from "./hub". Written by the app (bun run sandbox). */
import { join } from "node:path";
import { connect } from ${JSON.stringify(pathToFileURL(join(REPO, "scripts", "hub.ts")).href)};

/** Calls a tool: its text and the paths of its pictures; throws when it fails. */
export const { hub, main } = connect(join(import.meta.dir, ".."));

if (import.meta.main) await main(process.argv.slice(2));
`,
    },
    // Company data: kept out of a repository made here by mistake.
    ".gitignore": { text: "documentation/\ninput/\noutput/\nlogs/\n", once: true },
    "memory/MEMORY.md": { text: MEMORY, once: true },
    "input/README.md": folder("The user's files for the work (read only for the agent)."),
    "output/README.md": folder("What the agent makes; the pictures of its tools in pictures/."),
    "logs/README.md": folder("Every tool call, one JSON file each: logs/<day>/<time>-<tool>.json (at, tool, args, ms, ok, result, pictures)."),
  };
}

/** Makes a sandbox, or brings the one that is there up to date (`kept`: its files changed by the user). */
export async function makeSandbox(folder: string): Promise<{ project: ProjectRow; written: string[]; kept: string[] }> {
  const asked = resolve(folder);
  // Checked before anything is made: the nearest folder that exists gives the real place.
  let up = asked;
  while (!existsSync(up)) up = dirname(up);
  if (inside(REPO, realpathSync.native(up))) throw new Error(`${asked} is in the app's own folder: its agent would read the app's instructions (CLAUDE.md). Choose a folder elsewhere, e.g. ${DEFAULT_FOLDER}.`);
  await mkdir(asked, { recursive: true });
  const project = await createProject({ path: asked, name: "Sandbox" });
  const mark: Mark = await readFile(join(project.path, MARK), "utf8").then((t) => JSON.parse(t) as Mark, () => ({ app: REPO, files: {} }));
  const files: Mark["files"] = {};
  const written: string[] = [];
  const kept: string[] = [];
  for (const [path, { text, once }] of Object.entries(template(currentUserId()))) {
    const abs = join(project.path, path);
    const there = await readFile(abs, "utf8").catch(() => undefined);
    if (there !== undefined && (once || hash(there) === hash(text))) {
      if (!once) files[path] = hash(text);
      continue;
    }
    if (there !== undefined && hash(there) !== mark.files[path]) {
      kept.push(path);
      if (mark.files[path]) files[path] = mark.files[path];
      continue;
    }
    await mkdir(dirname(abs), { recursive: true });
    await writeFile(abs, text);
    if (!once) files[path] = hash(text);
    written.push(path);
  }
  await writeFile(join(project.path, MARK), json({ app: REPO, files }));
  await syncDocumentation(project);
  return { project, written, kept };
}
