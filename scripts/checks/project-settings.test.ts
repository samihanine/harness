/** A project's settings: Library items kept out, commands, the Teams chats linked to it, and the move of earlier assistants into projects. */
import { Database } from "bun:sqlite";
import { afterAll, expect, test } from "bun:test";
import { realpathSync } from "node:fs";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import type { TeamsMessage } from "../../server/teams/api";

const dir = realpathSync(await mkdtemp(join(tmpdir(), "assistant-settings-")));
process.env.HUB_DATA_DIR = join(dir, "data");
process.env.HUB_DB = join(dir, "test.db");
const { asUser, row, rows, run } = await import("../../server/db");
const projects = await import("../../server/projects");
const access = await import("../../server/library/access");
const { runSql } = await import("../../server/db/sql");
const { useTeamsApi } = await import("../../server/teams/api");
const teams = await import("../../server/teams/bot");
const { projectFiles } = await import("../../src/tools/teams/project-files");
afterAll(() => rm(dir, { recursive: true, force: true }));
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");
run("INSERT INTO dataset (id, name, pbi_id, owner_id, public) VALUES (1, 'Sales', 'x1', 1, 0), (2, 'HR', 'x2', 1, 0)");
run("INSERT INTO report (id, name, kind, owner_id, public, dataset_id) VALUES (1, 'Sales report', 'library', 1, 0, 1), (2, 'HR report', 'library', 1, 0, 2)");
await mkdir(join(dir, "p", "Teams", "other"), { recursive: true });
await writeFile(join(dir, "p", "plan.md"), "The target is 42.");
await writeFile(join(dir, "p", "Teams", "other", "private.md"), "For the other chat: target 7.");
const project = await asUser(1, () => projects.createProject({ name: "P", path: join(dir, "p") }));

test("an item unchecked in a project does not exist for its assistant, the others do", async () => {
  const names = (excluded: string | null) => asUser(1, () => access.withAccess({ excluded }, async () => {
    return JSON.stringify((await runSql(["SELECT name FROM report ORDER BY id"], { userId: 1, writable: [] })).results);
  }));
  expect(await names(null)).toContain("HR report");
  const kept = await names("report:2, dataset:2");
  expect(kept).toContain("Sales report");
  expect(kept).not.toContain("HR report");
  // Back to all: another list never reuses the limited reading.
  expect(await names(null)).toContain("HR report");
});

test("commands are off until they are turned on", () => {
  expect(row<{ commands: number }>("SELECT commands FROM project WHERE id = ?", project.id)?.commands).toBe(0);
});

test("a linked Teams chat starts without answers; turned on, it answers from then on; another user cannot reach it", async () => {
  const messages: TeamsMessage[] = [{ id: "1", createdDateTime: "2026-01-01T10:00:00Z", messageType: "message", from: { user: { id: "bob", displayName: "Bob" } }, body: { contentType: "html", content: "<p>Hello <b>all</b></p>" }, attachments: [{ contentType: "messageReference", content: JSON.stringify({ messagePreview: "Before", messageSender: { user: { displayName: "Ann" } } }) }, { contentType: "reference", name: "a.xlsx", contentUrl: "https://x.sharepoint.com/a.xlsx" }] } as TeamsMessage];
  useTeamsApi({
    me: async () => ({ id: "me", displayName: "Me" }),
    chat: async () => ({ id: "19:x@thread.v2", chatType: "group", topic: "Sales team" }),
    lastMessage: async () => ({ id: "1", createdDateTime: "2026-01-01T10:00:00Z" }),
    messages: async () => messages, pictures: async () => [], send: async () => "9",
  } as never);
  const s = await teams.createTeams(1, project.id);
  // One assistant per project.
  expect((await teams.createTeams(1, project.id)).id).toBe(s.id);
  await expect((async () => teams.createTeams(2, project.id))()).rejects.toThrow();
  await teams.updateTeams({ chats: [{ id: "19:x@thread.v2", name: "Sales team" }] }, s.id, 1);
  const [chat] = await teams.linkedChats(1);
  expect(chat).toMatchObject({ projectId: project.id, name: "Sales team", enabled: false });
  expect(await teams.linkedChats(2)).toEqual([]);
  const shown = await teams.linkedChat(chat.id, 1);
  expect(shown.messages[0]).toMatchObject({ from: "Bob", html: "<p>Hello <b>all</b></p>", mine: false, quote: { from: "Ann", text: "Before" }, files: [{ name: "a.xlsx" }] });
  await expect((async () => teams.answerChat(chat.id, 2, true))()).rejects.toThrow("no longer linked");
  expect((await teams.answerChat(chat.id, 1, true)).enabled).toBe(true);
  // The row (its address) stays the same.
  expect((await teams.linkedChats(1))[0]).toMatchObject({ id: chat.id, enabled: true });
  await teams.answerChat(chat.id, 1, false);

  const ctx: any = { userId: 1, scope: { teams: { messengerId: Number(s.id) } }, project, conversation: { id: "t", scratch: {} }, status: () => undefined, effect: () => undefined, signal: new AbortController().signal };
  const use = (a: any) => asUser(1, async () => { const o = await projectFiles.run(projectFiles.args.parse(a), ctx); return typeof o === "string" ? o : o.text; });
  expect(await use({ action: "read", path: "plan.md" })).toContain("42");
  expect(await use({ action: "list" })).not.toContain("private");
  const found = await use({ action: "search", pattern: "target" });
  expect(found).toContain("plan.md");
  expect(found).not.toContain("other chat");
  for (const path of ["Teams/other/private.md", "x/../Teams/other/private.md", "teams/other"]) await expect(use({ action: "read", path })).rejects.toThrow();
  await expect(use({ action: "read", path: "../data" })).rejects.toThrow();
});

test("deleting a project takes its Teams assistant with it", async () => {
  await asUser(1, () => projects.removeProject(project.id));
  expect(rows("SELECT id FROM messenger")).toEqual([]);
});

test("the earlier assistants become projects: their items first, their chats answered as before", async () => {
  const db = new Database(":memory:");
  const apply = async (name: string) => { for (const s of (await readFile(`server/db/migrations/${name}.sql`, "utf8")).split("--> statement-breakpoint")) if (s.trim()) db.exec(s); };
  await apply("0000_init");
  db.exec("INSERT INTO user (id, account, name) VALUES (1,'a','A'); INSERT INTO project (id, owner_id, name, path, kind) VALUES (5,1,'Bot','/x','teams'),(6,1,'Other','/y','project')");
  db.exec("INSERT INTO messenger (id, owner_id, name, project_id, enabled) VALUES (1,1,'Bot',5,1),(2,1,'Off',NULL,0); INSERT INTO messenger_chat (messenger_id, chat_id) VALUES (1,'c1'),(2,'c2'); INSERT INTO messenger_item (messenger_id, kind, item_id) VALUES (1,'report',3),(1,'dataset',4)");
  await apply("0001_projects");
  expect(db.query("SELECT kind, favorites, commands FROM project ORDER BY id").all()).toEqual([{ kind: "project", favorites: expect.stringMatching(/^(report:3, dataset:4|dataset:4, report:3)$/), commands: 0 }, { kind: "project", favorites: null, commands: 0 }]);
  expect(db.query("SELECT chat_id, enabled FROM messenger_chat ORDER BY chat_id").all()).toEqual([{ chat_id: "c1", enabled: 1 }, { chat_id: "c2", enabled: 0 }]);
});
