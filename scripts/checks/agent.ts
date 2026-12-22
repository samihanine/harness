/**
 * Runs chat turns from the command line, in a folder (a project), as the signed-in user:
 *   bun scripts/checks/agent.ts <folder> '<message>' ['<answer>' …]
 * HUB_PROVIDER / HUB_MODEL: another provider for this check only. HUB_ALLOW=1: scripts and deletions are allowed
 * (refused otherwise). HUB_DB: a throwaway database.
 */
import { resolve } from "node:path";
import { browserResult, runChat } from "@server/agent/run";
import { closeBrowser } from "@server/capture/browser";
import { asUser, row } from "@server/db";
import { defaultUserId, userOf } from "@server/ms/auth";
import { createProject, type ProjectRow } from "@server/projects";
import { settings } from "@server/settings";

const s = await settings();
if (process.env.HUB_PROVIDER) s.ai.provider = process.env.HUB_PROVIDER as never;
if (process.env.HUB_MODEL) s.ai.model = process.env.HUB_MODEL;
const [folder, ...messages] = process.argv.slice(2);
const userId = defaultUserId() ?? userOf("agent-check@local");
const path = resolve(folder);
const conv = `check-${Date.now()}`;
await asUser(userId, async () => {
  const project = row<ProjectRow>("SELECT * FROM project WHERE path = ? AND owner_id = ?", path, userId) ?? (await createProject({ name: "Check", path }));
  for (const message of messages) {
    const t = Date.now();
    let text = "";
    console.log(`\n=== USER: ${message}`);
    await runChat({ conversationId: conv, screen: "chat", message, projectId: project.id, scope: { viewer: { tabs: [] } } }, (e) => {
      if (e.type === "text") text += e.text;
      else if (e.type === "tool" && e.status !== "running") console.log(`[${e.name} ${e.status} ${e.ms}ms${e.images ? ` 🖼${e.images}` : ""}] ${JSON.stringify(e.args).slice(0, 220)}\n   → ${(e.result ?? "").slice(0, 260).replace(/\n/g, "\n     ")}`);
      else if (e.type === "effect") console.log(`[effect ${e.name}] ${JSON.stringify(e.data)?.slice(0, 500)}`);
      else if (e.type === "approval") (console.log(`[approval ${e.approval.kind}] ${e.approval.title}`), setTimeout(() => browserResult(e.callId, process.env.HUB_ALLOW === "1")));
      else if (e.type === "client_tool") (console.log(`[browser ${e.name}] (no browser here)`), setTimeout(() => browserResult(e.callId, undefined, "No browser here.")));
      else if (e.type === "error") console.log(`[ERROR] ${e.error}`);
    }, new AbortController().signal);
    console.log(`--- answer (${((Date.now() - t) / 1000).toFixed(0)} s) ---\n${text}`);
  }
});
await closeBrowser();
process.exit(0);
