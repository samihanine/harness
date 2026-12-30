/** What the app's own assistant is told of a sandbox it works in. */
import { existsSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { SANDBOX_IN_APP, TOOLS_HEADING } from "@/prompts/sandbox";

/** The file that makes a folder a sandbox: where the app's sources are, and what was written by it. */
export const MARK = ".sandbox.json";
export const isSandbox = (path: string) => existsSync(join(path, MARK));

/** Its AGENTS.md without the list of tools (the app's assistant has them), and its memory. */
export async function sandboxText(path: string, agents: string) {
  const memory = await readFile(join(path, "memory", "MEMORY.md"), "utf8").catch(() => "");
  return [SANDBOX_IN_APP, agents.split(`\n${TOOLS_HEADING}`)[0].trim(), memory.trim() && `Its memory/MEMORY.md:\n${memory.trim().slice(0, 8_000)}`].filter(Boolean).join("\n\n");
}
