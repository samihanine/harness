/** The general chat's tools: the viewer's tabs, attached files, a computer folder (through a fake browser), documents sent. */
import { afterAll, expect, test } from "bun:test";
import ExcelJS from "exceljs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-chat-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const { row, run } = await import("../../server/db");
const { saveFile, readStoredFile } = await import("../../server/files");
const { loadBook } = await import("../../server/workbook/engine");
const viewer = await import("../../src/tools/chat/viewer");
const files = await import("../../src/tools/chat/files");
const excel = await import("../../src/tools/excel/excel");
afterAll(() => rm(dir, { recursive: true, force: true }));
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");
run("INSERT INTO conversation (id, owner_id, screen, title) VALUES ('c1', 1, 'chat', 'Test')");

/** A folder of the computer as the browser would serve it: paths → bytes. */
const disk = new Map<string, Uint8Array>();
const isText = (p: string) => /\.(md|csv|json|txt)$/.test(p);
async function browser(action: string, a: any) {
  if (action === "computer.list") return { entries: [...disk.keys()].filter((p) => p.startsWith(a.path ?? "")).map((p) => ({ path: p, size: disk.get(p)!.byteLength })), more: 0 };
  if (action === "computer.read") {
    const d = disk.get(a.path);
    if (!d) throw new Error(`No file ${a.path}`);
    return isText(a.path) ? { size: d.byteLength, text: new TextDecoder().decode(d) } : { size: d.byteLength, base64: Buffer.from(d).toString("base64") };
  }
  if (action === "computer.write") {
    const replaced = disk.has(a.path);
    disk.set(a.path, a.text !== undefined ? new TextEncoder().encode(a.text) : Uint8Array.from(Buffer.from(a.base64, "base64")));
    return { replaced, size: disk.get(a.path)!.byteLength };
  }
  throw new Error(`No action ${action}`);
}

const effects: { name: string; data: any }[] = [];
const ctx = (folders = [{ name: "Work", access: "granted" }]): any => ({
  userId: 1,
  scope: { folders, viewer: { tabs: [] } },
  writable: [{ kind: "conversation", id: "c1" }],
  conversation: { id: "c1", screen: "chat", asked: true, scratch: {} },
  browser,
  effect: (name: string, data: unknown) => effects.push({ name, data }),
  status: () => undefined,
  signal: new AbortController().signal,
});

test("tabs: shown, replaced, closed, kept with the conversation; wrong ones refused", async () => {
  const c = ctx();
  const note = String(await viewer.showTab.run({ kind: "markdown", markdown: "# Hello", title: "Note" }, c));
  const first = c.conversation.scratch.viewer.tabs[0].id;
  expect(note).toContain(`Shown in tab ${first} "Note"`);
  const f = await saveFile(new TextEncoder().encode("a,b\n1,2"), "data.csv", "text/csv");
  await viewer.showTab.run({ kind: "file", file_id: f.id }, c);
  await viewer.showTab.run({ kind: "folder", folder: "Work" }, c);
  expect(c.conversation.scratch.viewer.tabs.map((t: any) => t.title)).toEqual(["Note", "data.csv", "Work"]);
  // The same tab shows something else.
  await viewer.showTab.run({ kind: "markdown", markdown: "Bye", tab_id: first }, c);
  expect(c.conversation.scratch.viewer.tabs[0].markdown).toBe("Bye");
  expect(c.conversation.scratch.viewer.active).toBe(first);
  await expect(viewer.showTab.run({ kind: "report", report_id: 99 }, c)).rejects.toThrow("No report 99");
  await expect(viewer.showTab.run({ kind: "folder", folder: "Other" }, c)).rejects.toThrow('No computer folder "Other"');
  await expect(viewer.showTab.run({ kind: "workbook", workbook_id: 5 }, c)).rejects.toThrow("No workbook 5");
  await expect(viewer.closeTabs.run({ close: ["nope"] }, c)).rejects.toThrow("No tab nope");
  const left = String(await viewer.closeTabs.run({ close: [first] }, c));
  expect(left).not.toContain("Bye");
  const kept = JSON.parse(row<{ tabs: string }>("SELECT tabs FROM conversation WHERE id = 'c1'")!.tabs);
  expect(kept.tabs.map((t: any) => t.title)).toEqual(["data.csv", "Work"]);
  expect(effects.filter((e) => e.name === "viewer").at(-1)!.data.conversation).toBe("c1");
});

test("files: listed, read as text or markdown, an Excel file changed and written back, documents attached", async () => {
  const b = new ExcelJS.Workbook();
  b.addWorksheet("Budget").addRows([["Item", "Cost"], ["Rent", 1000], ["Food", 400]]);
  disk.set("budget/2026.xlsx", new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  disk.set("notes.md", new TextEncoder().encode("# Notes\nKeep costs down."));
  const c = ctx();

  expect(String(await files.listFiles.run({}, c))).toContain("budget/2026.xlsx");
  expect(String(await files.readFile.run({ path: "notes.md" }, c))).toContain("Keep costs down.");
  // An Excel file read as markdown (a table per sheet), and kept as a file of the app.
  const md = String(await files.readFile.run({ path: "budget/2026.xlsx" }, c));
  expect(md).toContain("| Rent | 1000 |");
  expect(md).toContain("open_file as workbook");
  // Changed as a workbook, then written back over the file.
  const opened = String(await files.openFile.run({ path: "budget/2026.xlsx", as: "workbook" }, c));
  const id = Number(opened.match(/Workbook (\d+)/)![1]);
  expect(c.item).toBeUndefined(); // several documents: none becomes the conversation's only element
  expect(row<{ created: string }>("SELECT created FROM conversation WHERE id = 'c1'")!.created).toContain(`workbook:${id}`);
  await excel.editExcel.run({ workbook_id: id, operations: [{ op: "set", cell: "A4", values: [["Total", "=SUM(B2:B3)"]] }] }, c);
  expect(String(await files.writeFile.run({ path: "budget/2026.xlsx", document: { kind: "workbook", id } }, c))).toContain("Replaced");
  const back = new ExcelJS.Workbook();
  await back.xlsx.load(Buffer.from(disk.get("budget/2026.xlsx")!) as never);
  expect((back.getWorksheet("Budget")!.getCell("B4").value as { formula: string }).formula).toBe("SUM(B2:B3)");
  // Text written; a binary file refused as text; nothing outside the folder.
  await files.writeFile.run({ path: "out/summary.md", text: "# Summary" }, c);
  expect(new TextDecoder().decode(disk.get("out/summary.md")!)).toBe("# Summary");
  await expect(files.writeFile.run({ path: "x.xlsx", text: "no" }, c)).rejects.toThrow("not a text file");
  await expect(files.writeFile.run({ path: "../evil.md", text: "no" }, c)).rejects.toThrow("Not a path inside");
  await expect(files.readFile.run({ path: "notes.md" }, ctx([]))).rejects.toThrow("No folder of the computer");
  await expect(files.readFile.run({ path: "notes.md" }, ctx([{ name: "Work", access: "prompt" }]))).rejects.toThrow("permission");
  // Sent with the answer: the workbook as its file, and a text file written for it.
  const said = String(await files.attachFile.run({ document: { kind: "workbook", id } }, c));
  const sent = effects.filter((e) => e.name === "file").at(-1)!.data;
  expect(said).toContain(sent.id);
  expect((await readStoredFile(sent.id)).data.byteLength).toBeGreaterThan(1000);
  await files.attachFile.run({ name: "plan.md", text: "# Plan" }, c);
  expect(effects.filter((e) => e.name === "file").at(-1)!.data.name).toBe("plan.md");
  await expect(files.attachFile.run({ document: { kind: "workbook", id } }, { ...c, userId: 2 })).rejects.toThrow("No workbook");
  expect((await loadBook(id)).getWorksheet("Budget")).toBeDefined();
});
