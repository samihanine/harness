/** A Microsoft call still throttled when its deadline comes says so (not "The operation was aborted"), and is marked transient. */
import { afterAll, expect, mock, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-graph-deadline-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const originalFetch = globalThis.fetch;
globalThis.fetch = Object.assign(mock(async (input: string | URL | Request) =>
  String(input).includes("login.microsoftonline.com")
    ? Response.json({ access_token: "t", refresh_token: "r", expires_in: 3600 })
    : new Response("busy", { status: 503, headers: { "retry-after": "1" } })), { preconnect: originalFetch.preconnect });
const { graph } = await import("../../server/ms/api");
const { asUser, run } = await import("../../server/db");
const { userOf } = await import("../../server/ms/auth");
const userId = userOf("test@local");
run("INSERT INTO ms_token (user_id, refresh_token, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)", userId, "test-token");
afterAll(async () => { globalThis.fetch = originalFetch; await rm(dir, { recursive: true, force: true }); });

test("a throttled Graph call reaching its deadline names the call", async () => {
  const error = await asUser(userId, () => graph("/chats/x?$expand=members", undefined, undefined, AbortSignal.timeout(300))).catch((e) => e);
  expect(error.message).toContain("Microsoft Graph did not answer in time (GET /chats/x");
  expect(error.message).toContain("status 503");
  expect(error.transient).toBe(true);
});
