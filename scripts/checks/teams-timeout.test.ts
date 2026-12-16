import { afterAll, expect, mock, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-teams-timeout-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const originalFetch = globalThis.fetch;
const urls: string[] = [];
globalThis.fetch = Object.assign(mock(async (input: string | URL | Request, init?: RequestInit) => {
  urls.push(String(input));
  return new Promise<Response>((_resolve, reject) => {
    const signal = init?.signal;
    if (!signal) throw new Error("Missing abort signal");
    signal.addEventListener("abort", () => reject(signal.reason), { once: true });
  });
}), { preconnect: originalFetch.preconnect });
const { graph } = await import("../../server/ms/api");
const { asUser, run } = await import("../../server/db");
const { userOf } = await import("../../server/ms/auth");
const userId = userOf("test@local");
run("INSERT INTO ms_token (user_id, refresh_token, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)", userId, "test-token");
afterAll(async () => { globalThis.fetch = originalFetch; await rm(dir, { recursive: true, force: true }); });

test("aborting a Teams request also aborts its Microsoft token refresh", async () => {
  await expect(asUser(userId, () => graph("/me", undefined, undefined, AbortSignal.timeout(30)))).rejects.toThrow();
  expect(urls).toHaveLength(1);
  expect(urls[0]).toContain("login.microsoftonline.com");
});
