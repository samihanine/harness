/**
 * The Teams assistant on a fake chat: a data question (answered with a table), a teasing (a funny answer with a GIF),
 * people talking among themselves (no answer), its own message never answered. Needs the AI and a Power BI sign-in
 * (the model below must be readable).  bun scripts/checks/teams-mock.ts
 */
import { useTeamsApi, type TeamsMessage } from "@server/teams/api";
import { createTeams, teamsTick, updateTeams } from "@server/teams/bot";
import { closeBrowser } from "@server/capture/browser";
import { asUser, row, run } from "@server/db";
import { defaultUserId } from "@server/ms/auth";

const userId = defaultUserId();
if (!userId) throw new Error("Sign in first (bun dev, Settings › Power BI).");
const MODEL = "eda77871-2401-4255-ba6c-2fc3c66902a1";
const datasetId = row<{ id: number }>("SELECT id FROM dataset WHERE pbi_id = ?", MODEL)?.id
  ?? Number(run("INSERT INTO dataset (name, pbi_id, description, owner_id) VALUES ('Revenue Opportunities', ?, 'Le pipeline commercial.', ?)", MODEL, userId).lastInsertRowid);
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
const { id } = await asUser(userId, () => createTeams(userId));
await updateTeams({ enabled: true, chats: [{ id: "chat-1", name: "Équipe ventes" }], name: "Assistant", datasetIds: [datasetId], mode: "relevant" }, id, userId);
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
  await teamsTick(id, userId);
  console.log(`\n${sent.length} answers in all (its own messages never answered).`);
} finally {
  run("DELETE FROM messenger WHERE id = ?", id);
  await closeBrowser();
}
