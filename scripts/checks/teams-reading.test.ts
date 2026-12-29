/** A linked chat's messages are read without ever asking /me, once for the loop and the screen, and stay shown while Graph asks to wait. */
import { afterAll, expect, mock, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-teams-reading-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const originalFetch = globalThis.fetch;
const token = `h.${Buffer.from(JSON.stringify({ oid: "me-id", name: "Me" })).toString("base64url")}.s`;
const paths: string[] = [];
let throttled = false;
globalThis.fetch = Object.assign(mock(async (input: string | URL | Request) => {
  const url = String(input);
  if (url.includes("login.microsoftonline.com")) return Response.json({ access_token: token, refresh_token: "r", expires_in: 3600 });
  paths.push(url.replace("https://graph.microsoft.com/v1.0", ""));
  if (throttled) return new Response("busy", { status: 429, headers: { "retry-after": "60" } });
  const message = (id: string, from: string) => ({ id, createdDateTime: `2026-01-01T10:00:0${id}Z`, messageType: "message", from: { user: { id: from, displayName: from } }, body: { contentType: "text", content: `message ${id}` } });
  return Response.json({ value: [message("2", "me-id"), message("1", "other")] });
}), { preconnect: originalFetch.preconnect });
const { run, row } = await import("../../server/db");
const { userOf } = await import("../../server/ms/auth");
const { answerChat, createTeams, linkedChat, linkedChats, listTeams, teamsTick, updateTeams } = await import("../../server/teams/bot");
const userId = userOf("test@local");
run("INSERT INTO ms_token (user_id, refresh_token, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)", userId, "test-token");
const project = Number(run("INSERT INTO project (name, path, kind, owner_id) VALUES ('Test', ?, 'project', ?)", dir, userId).lastInsertRowid);
const { id } = await createTeams(userId, project);
await updateTeams({ chats: [{ id: "chat-1", name: "Chat", enabled: false }] }, id, userId);
const chat = row<{ id: number }>("SELECT id FROM messenger_chat WHERE messenger_id = ?", id)!.id;
afterAll(async () => { globalThis.fetch = originalFetch; await rm(dir, { recursive: true, force: true }); });

test("the messages are read, the user's own recognised, without /me", async () => {
  const { messages } = await linkedChat(chat, userId);
  expect(messages.map((m) => [m.id, m.mine])).toEqual([["1", false], ["2", true]]);
  expect(paths).toHaveLength(1);
  expect(paths.some((p) => p.startsWith("/me"))).toBe(false);
});

test("the loop's reading serves the screen", async () => {
  await answerChat(chat, userId, true);
  await teamsTick(id, userId);
  expect(paths).toHaveLength(2);
  expect((await linkedChat(chat, userId)).messages).toHaveLength(2);
  expect(paths).toHaveLength(2);
});

test("while Graph asks to wait, the last messages stay shown and nothing more is asked", async () => {
  throttled = true;
  await teamsTick(id, userId);
  expect((await listTeams(userId))[0].status).toStartWith("Microsoft limits the requests: the chats are read again at");
  expect((await linkedChats(userId))[0].error).toBeUndefined();
  const asked = paths.length;
  expect((await linkedChat(chat, userId)).messages).toHaveLength(2);
  expect(paths).toHaveLength(asked);
});
