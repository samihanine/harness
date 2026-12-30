/** `bun run sandbox [folder]`: makes a sandbox, or brings it up to date (server/sandbox/create.ts). */
import { asUser } from "@server/db";
import { defaultUserId } from "@server/ms/auth";
import { DEFAULT_FOLDER, makeSandbox } from "@server/sandbox/create";

const userId = defaultUserId();
if (!userId) {
  console.error("Nobody is signed in: start the app (bun dev), sign in to Microsoft in Settings, then run this again.");
  process.exit(1);
}
try {
  const { project, written, kept } = await asUser(userId, () => makeSandbox(process.argv[2] ?? DEFAULT_FOLDER));
  console.log(`Sandbox: ${project.path}\n${written.length ? `${written.length} files written.` : "Already up to date."}`);
  if (kept.length) console.log(`Changed by you, kept as they are: ${kept.join(", ")} (delete one and run this again for the app's version).`);
  console.log(`\nOpen that folder in VS Code (code "${project.path}"): Copilot and Claude Code read its AGENTS.md. It is also a project in the app.`);
  process.exit(0);
} catch (e) {
  console.error(e instanceof Error ? e.message : e);
  process.exit(1);
}
