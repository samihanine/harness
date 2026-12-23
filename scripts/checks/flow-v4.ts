/**
 * Drives the app in a headless browser against `bun dev` with the fake MAIA (maia-mock.ts, started here), screenshots in
 * .local/v4-*.png: a project on a folder, an analysis made by the assistant, a script to allow, a presentation, a
 * file changed by hand, the new-tab dialog, the project's settings, a linked Teams chat (made up here), the Library and
 * the Settings. A throwaway database:
 *   HUB_DB=/tmp/v4.db HUB_DATA_DIR=/tmp/v4 HUB_AI_PROVIDER=maia MAIA_URL=http://127.0.0.1:3399 MAIA_CLIENT_ID=id MAIA_CLIENT_SECRET=secret bun dev
 *   HUB_DB=/tmp/v4.db bun scripts/checks/flow-v4.ts
 */
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { chromium } from "playwright-core";
import { maiaMock } from "./maia-mock";

const APP = process.env.APP ?? "http://localhost:3300";
const mock = maiaMock();
const browser = await chromium.launch({ executablePath: process.env.CHROME ?? "/opt/pw-browsers/chromium" });
const page = await browser.newPage({ viewport: { width: 1500, height: 920 }, colorScheme: process.env.DARK ? "dark" : "light" });
page.setDefaultTimeout(8000);
const problems: string[] = [];
page.on("pageerror", (e) => problems.push(`page: ${e.message}`));
page.on("console", (m) => m.type() === "error" && !/path=gone\.md/.test(m.location().url) && problems.push(`console: ${m.text()} ${m.location().url}`));
page.on("dialog", (d) => void d.accept(d.defaultValue()));
let n = 0;
const shot = async (name: string) => (await page.waitForTimeout(400), await page.screenshot({ path: `.local/v4-${String(++n).padStart(2, "0")}-${name}.png` }), console.log(`✓ ${name}`));
const send = async (text: string) => {
  await page.getByLabel("Message", { exact: true }).fill(text);
  await page.keyboard.press("Enter");
};
const done = () => page.getByLabel("Stop").waitFor({ state: "detached", timeout: 30_000 });

async function flow() {
const folder = await mkdtemp(join(tmpdir(), "Sales review "));
const rows = ["Country,Month,Amount,Previous"];
for (const [i, c] of ["France", "Italy", "Japan", "United States"].entries()) for (let m = 1; m <= 8; m++) rows.push(`${c},2026-0${m},${Math.round(90_000 + 30_000 * (4 - i) + 9_000 * m * Math.sin(m + i))},${Math.round(80_000 + 28_000 * (4 - i))}`);
await writeFile(join(folder, "sales.csv"), rows.join("\n"));
await writeFile(join(folder, "notes.md"), "# Notes\n\nA first line.\n");

await page.goto(APP);
// Signed in without Microsoft: the throwaway database's session bound to a user of its own.
if (process.env.HUB_DB) {
  const { Database } = await import("bun:sqlite");
  await page.waitForTimeout(1500);
  const db = new Database(process.env.HUB_DB);
  db.run("INSERT INTO user (account, name) SELECT 'check@local', 'Check' WHERE NOT EXISTS (SELECT 1 FROM user WHERE account = 'check@local')");
  db.run("UPDATE session SET user_id = (SELECT id FROM user WHERE account = 'check@local') WHERE user_id IS NULL");
  // A Library to choose from.
  db.run("DELETE FROM report WHERE name LIKE 'Check %'");
  for (let i = 1; i <= 24; i++) db.run("INSERT INTO report (name, kind, owner_id) VALUES (?, 'library', (SELECT id FROM user WHERE account = 'check@local'))", [i === 3 ? "Check report with a very long name that goes on and on, past the width of any dialog, by country, by product line and by month 2026" : `Check report ${i}`]);
  db.close();
  problems.length = 0;
  await page.reload();
}
await page.getByRole("heading", { name: "What are we working on?" }).waitFor();
await shot("home");
await page.getByRole("button", { name: "New project" }).click();
await page.getByPlaceholder("Sales 2026").fill("Sales review");
await page.getByLabel("Folder", { exact: true }).fill(folder);
await shot("new-project");
await page.getByRole("button", { name: "Create the project" }).click();
await page.getByRole("heading", { name: "Sales review" }).waitFor();
await shot("project");

await send("Make an analysis");
await page.getByText("France leads").or(page.getByText("leads, and every")).first().waitFor({ timeout: 30_000 });
await done();
await page.waitForTimeout(800);
await shot("analysis");
// Commands are off in a new project: turned on in its settings.
await page.getByRole("button", { name: "Project settings" }).click();
if (await page.getByRole("switch", { name: /Terminal commands/ }).isChecked()) problems.push("commands are on by default");
await shot("settings-general");
await page.getByRole("switch", { name: /Terminal commands/ }).click();
await page.getByRole("dialog").getByRole("button", { name: "Library" }).click();
await page.getByRole("checkbox", { name: "Check report 5", exact: true }).uncheck();
await shot("settings-library");
await page.getByRole("dialog").getByRole("button", { name: "Teams" }).click();
await shot("settings-teams");
await page.setViewportSize({ width: 520, height: 700 });
await shot("settings-narrow");
await page.setViewportSize({ width: 1500, height: 920 });
await page.keyboard.press("Escape");
const kept = await page.evaluate(async () => (await (await fetch("/api/projects")).json()) as any);
if (!/"commands":1/.test(JSON.stringify(kept)) || !/"excluded":"report:\d+"/.test(JSON.stringify(kept))) problems.push("the project's settings were not saved");
await send("Run a script");
await page.getByRole("alertdialog").waitFor();
await shot("approval");
await page.getByRole("button", { name: "Allow", exact: true }).click();
await done();
if (!(await readFile(join(folder, "count.txt"), "utf8").catch(() => ""))) problems.push("the script wrote nothing");
await send("Make a deck");
await done();
await page.waitForTimeout(1500);
await shot("deck");
// A file opened from the tree and changed by hand.
await page.getByTitle("notes.md").first().click();
await page.getByRole("tab", { name: "Edit" }).click();
await page.locator(".cm-content").click();
await page.keyboard.press("Control+End");
await page.keyboard.type("Typed here.");
await page.waitForTimeout(2200);
if (!(await readFile(join(folder, "notes.md"), "utf8")).includes("Typed here.")) problems.push("the edited note was not saved");
await shot("note");
// Changed by another program: shown within a few seconds.
await page.getByRole("tab", { name: "Read" }).click();
await writeFile(join(folder, "notes.md"), "# Notes\n\nFrom another program.\n");
await page.getByText("From another program.").waitFor({ timeout: 10_000 });
await page.getByTitle("sales.csv").first().click();
await page.getByText("United States").first().waitFor();
await shot("csv");
await page.getByRole("button", { name: /full screen/i }).click();
await shot("full");
await page.keyboard.press("Escape");
// Deleted by another program: its tab closes.
await writeFile(join(folder, "gone.md"), "x");
await page.getByTitle("gone.md").first().click();
await page.getByRole("tab", { name: "gone.md" }).waitFor();
await rm(join(folder, "gone.md"));
await page.getByRole("tab", { name: "gone.md" }).waitFor({ state: "detached", timeout: 12_000 });
// More rows than a page.
await writeFile(join(folder, "long.csv"), ["N,V", ...Array.from({ length: 2500 }, (_, i) => `row ${i + 1},${i}`)].join("\n"));
await page.getByTitle("long.csv").first().click();
await page.getByText("row 1", { exact: true }).waitFor();
await page.getByRole("button", { name: /next/i }).last().click();
await page.getByText("row 1500", { exact: true }).waitFor();
await shot("csv-page-2");
await page.getByLabel("Open a tab").click();
await shot("new-tab");
await page.getByRole("button", { name: /New document/ }).click();
await shot("new-kind");
await page.getByRole("button", { name: /Excel workbook/ }).click();
await page.getByPlaceholder("Sales review", { exact: true }).fill("Plan");
await page.getByRole("button", { name: "Create", exact: true }).click();
await page.getByRole("tab", { name: "Plan.xlsx" }).waitFor();
await shot("excel");
// Read again whole: the messages, the tabs.
await page.reload();
await page.getByRole("tab", { name: "Sales.mdx" }).waitFor();
await page.getByText("Counted: see count.txt.").waitFor();
await send("ask me");
await done();
await shot("ask");
// Without a project.
await page.getByRole("button", { name: "New chat", exact: true }).click();
await send("Hello there");
await page.getByText("Understood.").waitFor();
await done();
await shot("alone");
await page.getByRole("button", { name: "Search chats" }).click();
await page.getByPlaceholder("Search chats").fill("analysis");
await shot("search");
await page.keyboard.press("Escape");
await page.getByRole("button", { name: "Library", exact: true }).click();
await page.waitForTimeout(800);
await shot("library");
await page.getByRole("button", { name: "Settings", exact: true }).click();
await page.getByRole("button", { name: "AI", exact: true }).click();
await shot("settings");
// A Teams chat linked to the project: made up here, its answers turned on.
const projectId = await page.evaluate(async () => { const x = await (await fetch("/api/projects")).json(); return (x.projects ?? x).find((p: any) => p.name === "Sales review").id; });
let enabled = false;
const chat = () => ({ id: 1, messengerId: 1, projectId, name: "Sales team — weekly", enabled, answering: false });
const at = (m: number) => new Date(Date.parse("2026-11-02T09:00:00Z") + m * 60_000).toISOString();
const teamsMessages = [
  { id: "1", at: at(0), from: "Alice Martin", mine: false, assistant: false, html: '<p>Hi <at id="0">Me</at>, the figures for <b>October</b>?</p><script>window.hacked = 1</script><img src="x" onerror="window.hacked = 1"><a href="javascript:window.hacked=1">bad</a>', files: [{ name: "October.xlsx", url: "https://example.sharepoint.com/October.xlsx" }] },
  { id: "2", at: at(1), from: "Bob Lee", mine: false, assistant: false, html: "<p>Same question</p><ul><li>France</li><li>Italy</li></ul>", files: [] },
  { id: "3", at: at(2), from: "Me", mine: true, assistant: true, html: "<p>🤖 <b>Assistant</b></p><table><tr><th>Country</th><th>Amount</th></tr><tr><td>France</td><td>210 k€</td></tr><tr><td>Italy</td><td>180 k€</td></tr></table>", quote: { from: "Alice Martin", text: "Hi Me, the figures for October?" }, files: [] },
];
await page.route(/\/api\/teams\/chats(\/1)?(\?.*)?$/, async (r) => {
  if (r.request().method() === "PATCH") return (enabled = JSON.parse(r.request().postData()!).enabled), r.fulfill({ json: chat() });
  return r.fulfill({ json: /chats\/1/.test(r.request().url()) ? { chat: chat(), messages: r.request().url().includes("before") ? [] : teamsMessages } : [chat()] });
});
await page.goto(`${APP}/?t=1`);
await page.getByText("210 k€").waitFor();
await page.getByRole("switch", { name: "Answers in this chat" }).click();
await page.getByText("Answers on").waitFor();
await page.getByRole("button", { name: /Sales team/ }).first().waitFor();
if (await page.evaluate(() => (window as any).hacked)) problems.push("a Teams message ran a script");
await shot("teams-chat");
}
await flow().catch(async (e) => (problems.push(String(e).slice(0, 400)), await page.screenshot({ path: ".local/v4-failed.png" })));
console.log(problems.length ? `PROBLEMS\n${[...new Set(problems)].join("\n")}` : "No problem.");
await browser.close();
mock.stop();
process.exit(problems.length ? 1 : 0);
