/**
 * The Teams assistant on a fake chat: a data question (answered with a table), a teasing (a funny answer with a GIF),
 * people talking among themselves (no answer), its own message never answered. Needs the AI and a Power BI sign-in
 * (the model below must be readable).  bun scripts/checks/teams-mock.ts
 */
import { mkdtemp, readdir } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { folderOfMessenger } from "@server/projects";
import { useTeamsApi, type TeamsMessage } from "@server/teams/api";
import { createTeams, teamsTick, updateTeams } from "@server/teams/bot";
import { closeBrowser } from "@server/capture/browser";
import { asUser, row, run } from "@server/db";
import { defaultUserId, userOf } from "@server/ms/auth";

// A throwaway database: no Power BI, the figures are refused but the rest answers.
const userId = defaultUserId() ?? (process.env.HUB_DB ? userOf("teams-check@local") : undefined);
if (!userId) throw new Error("Sign in first (bun dev, Settings › Power BI).");
const MODEL = "eda77871-2401-4255-ba6c-2fc3c66902a1";
const { settings } = await import("@server/settings");
if (process.env.HUB_PROVIDER) (await settings()).ai.provider = process.env.HUB_PROVIDER as never;
if (process.env.HUB_MODEL) (await settings()).ai.model = process.env.HUB_MODEL;
if (!row("SELECT id FROM dataset WHERE pbi_id = ?", MODEL))
  run("INSERT INTO dataset (name, pbi_id, description, owner_id) VALUES ('Revenue Opportunities', ?, 'Le pipeline commercial.', ?)", MODEL, userId);
const messages: TeamsMessage[] = [];
const sent: string[] = [];
let n = 0;
const say = (who: string, text: string) => messages.push({ id: String(++n), createdDateTime: new Date(Date.now() + n * 1000).toISOString(), messageType: "message", from: { user: { id: who, displayName: who } }, body: { contentType: "html", content: `<p>${text}</p>` } });
useTeamsApi({
  me: async () => ({ id: "me", displayName: "Sami" }),
  chat: async () => ({ id: "chat-1", chatType: "group", topic: "Équipe ventes" }),
  lastMessage: async () => (messages.length ? { id: messages.at(-1)!.id, createdDateTime: messages.at(-1)!.createdDateTime } : undefined),
  messages: async (_c, top) => [...messages].reverse().slice(0, top),
  pictures: async () => [],
  async send(_c, html, gif) {
    sent.push(`${html}${gif ? " [GIF]" : ""}`);
    messages.push({ id: String(++n), createdDateTime: new Date(Date.now() + n * 1000).toISOString(), messageType: "message", from: { user: { id: "me", displayName: "Sami" } }, body: { contentType: "html", content: html } });
    return String(n);
  },
});
const project = run("INSERT INTO project (name, path, kind, owner_id) VALUES ('Teams check', ?, 'project', ?)", await mkdtemp(join(tmpdir(), "teams-check-")), userId).lastInsertRowid;
const { id } = await createTeams(userId, Number(project));
await updateTeams({ chats: [{ id: "chat-1", name: "Équipe ventes", enabled: true }], name: "Assistant", capabilities: { dax: true, gif: true, excel: true, powerpoint: false, powerbi: false, files: false }, mode: "relevant" }, id, userId);
const turn = async (who: string, text: string) => {
  say(who, text);
  const before = sent.length;
  await teamsTick(id, userId);
  console.log(`\n${who}: ${text}\n→ ${sent.length > before ? sent.at(-1) : "(no answer)"}`);
};
try {
  await turn("Alice", "Assistant, quel est le revenu par région ?");
  await turn("Bob", "Quelqu'un vient au resto ce midi ?");
  await turn("Alice", "t'es vraiment trop fort Assistant 😄 merci j'ai ma réponse");
  await turn("Alice", "Assistant, prépare un fichier CSV dans ton dossier avec nos objectifs : Paris 120, Milan 80. Ne l'envoie pas encore.");
  console.log(`In its folder: ${(await asUser(userId, () => folderOfMessenger(Number(id)).then((f) => readdir(f.path, { recursive: true })))).join(", ")}`);
  await teamsTick(id, userId);
  console.log(`\n${sent.length} answers in all (its own messages never answered).`);
} finally {
  run("DELETE FROM messenger WHERE id = ?", id);
  run("DELETE FROM project WHERE id = ?", project);
  await closeBrowser();
}
