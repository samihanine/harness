/** Projects: folders and what stays inside them, the file tools, versions and undo, scripts, a conversation moved, documents made, analyses on files. */
import { afterAll, expect, test } from "bun:test";
import { existsSync, realpathSync } from "node:fs";
import { mkdir, mkdtemp, readFile, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import ExcelJS from "exceljs";
import type { ProjectRow } from "../../server/projects";

const dir = realpathSync(await mkdtemp(join(tmpdir(), "assistant-projects-")));
process.env.HUB_DATA_DIR = join(dir, "data");
process.env.HUB_DB = join(dir, "test.db");
const { asUser, row, run } = await import("../../server/db");
const projects = await import("../../server/projects");
const { revisions, undoRevision } = await import("../../server/projects/versions");
const files = await import("../../src/tools/files/files");
const viewer = await import("../../src/tools/files/viewer");
const docs = await import("../../src/tools/files/documents");
const analysis = await import("../../src/tools/analysis/analysis");
afterAll(() => rm(dir, { recursive: true, force: true }));
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");

const effects: { name: string; data: any }[] = [];
const asked: any[] = [];
let answer = true;
const context = (project: ProjectRow, conversation = "c1"): any => ({
  userId: 1, scope: { viewer: { tabs: [] } }, project, writable: [], conversation: { id: conversation, screen: "chat", asked: true, scratch: {} },
  browser: async () => Promise.reject(new Error("no browser")),
  approve: async (a: any) => { asked.push(a); if (!answer) throw new Error("The user refused."); },
  effect: (name: string, data: unknown) => effects.push({ name, data }), status: () => undefined, signal: new AbortController().signal,
});
const as = <T>(fn: () => Promise<T>) => asUser(1, fn);
const folder = async (name: string) => (await mkdir(join(dir, name), { recursive: true }), as(() => projects.createProject({ name, path: join(dir, name) })));

test("a project's paths never leave its folder, nor reach another user's project", async () => {
  const p = await folder("safe");
  await writeFile(join(dir, "secret.txt"), "no");
  await symlink(dir, join(p.path, "out"));
  for (const bad of ["../secret.txt", "a/../../secret.txt", "out/secret.txt", "C:/Windows/x", "/../secret.txt"]) {
    let read: string | undefined;
    try { read = await readFile(projects.resolvePath(p, bad), "utf8"); } catch {}
    expect(read).toBeUndefined();
  }
  expect(() => asUser(2, () => projects.projectRow(p.id))).toThrow();
  // The app's own data is not a project.
  await expect(as(() => projects.createProject({ name: "x", path: join(dir, "data") }))).rejects.toThrow();
  // Removed from the app: the user's folder stays.
  await as(() => projects.removeProject(p.id));
  expect(existsSync(join(dir, "safe"))).toBe(true);
});

test("files written, edited, moved, deleted (when agreed); each change undone, unless changed since", async () => {
  const p = await folder("work");
  const c = context(p);
  await as(async () => {
    await files.writeFile.run({ path: "notes/a.md", text: "# A\nold line\nold line" }, c);
    await expect(files.editFile.run({ path: "notes/a.md", edits: [{ old: "old line", new: "x" }] }, c)).rejects.toThrow("2 times");
    await expect(files.editFile.run({ path: "notes/a.md", edits: [{ old: "nope", new: "x" }] }, c)).rejects.toThrow("not in");
    await files.editFile.run({ path: "notes/a.md", edits: [{ old: "# A", new: "# B" }, { old: "old line", new: "new", all: true }] }, c);
    expect(await readFile(join(p.path, "notes/a.md"), "utf8")).toBe("# B\nnew\nnew");
    expect(effects.at(-1)).toEqual({ name: "files", data: ["notes/a.md"] });
    await files.moveFile.run({ from: "notes/a.md", to: "b.md" }, c);
    expect(existsSync(join(p.path, "b.md")) && !existsSync(join(p.path, "notes/a.md"))).toBe(true);
    await files.undoChanges.run({}, c);
    expect(existsSync(join(p.path, "notes/a.md")) && !existsSync(join(p.path, "b.md"))).toBe(true);
    await files.undoChanges.run({}, c);
    expect(await readFile(join(p.path, "notes/a.md"), "utf8")).toContain("# A");
    // Refused, then agreed.
    answer = false;
    await expect(files.deleteFiles.run({ paths: ["notes"] }, c)).rejects.toThrow("refused");
    expect(existsSync(join(p.path, "notes/a.md"))).toBe(true);
    answer = true;
    await files.deleteFiles.run({ paths: ["notes"] }, c);
    expect(existsSync(join(p.path, "notes"))).toBe(false);
    expect(asked.at(-1).kind).toBe("delete");
    await files.undoChanges.run({}, c);
    expect(existsSync(join(p.path, "notes/a.md"))).toBe(true);
    // Changed by the user since: left alone.
    await files.writeFile.run({ path: "c.txt", text: "1" }, c);
    await writeFile(join(p.path, "c.txt"), "the user's");
    await expect(undoRevision(p)).rejects.toThrow("changed since");
    expect(await readFile(join(p.path, "c.txt"), "utf8")).toBe("the user's");
    expect(revisions(p.id).length).toBeGreaterThan(4);
    // Wrong documents are written but said.
    expect(String(await files.writeFile.run({ path: "x.json", text: "{" }, c))).toContain("Error to fix");
    await expect(files.writeFile.run({ path: "x.xlsx", text: "a" }, c)).rejects.toThrow("Excel");
    expect(String(await files.searchFiles.run({ query: "old line" }, c))).toContain("notes/a.md:2");
    expect(String(await files.readFile.run({ path: "notes/a.md", from_line: 2, lines: 1 }, c))).toContain("lines 2–2 of 3");
  });
});

test("a script changes the project's files: asked first, its changes are a version", async () => {
  const p = await folder("script");
  await writeFile(join(p.path, "in.csv"), "n\n1\n2\n3");
  const c = context(p);
  await as(async () => {
    const said = String(await files.runScriptTool.run({ language: "javascript", purpose: "Sum the numbers", code: `const t = await Bun.file("in.csv").text(); const s = t.split("\\n").slice(1).reduce((a, x) => a + Number(x), 0); await Bun.write("out/sum.txt", String(s)); console.log("sum", s);` }, c));
    expect(asked.at(-1)).toMatchObject({ kind: "script", title: "Sum the numbers", language: "javascript" });
    expect(said).toContain("sum 6");
    expect(said).toContain("out/sum.txt");
    await files.undoChanges.run({}, c);
    expect(existsSync(join(p.path, "out"))).toBe(false);
    // The secrets of the app are not in a script's environment.
    process.env.ANTHROPIC_API_KEY = "secret-key";
    expect(String(await files.runScriptTool.run({ language: "javascript", purpose: "env", code: "console.log(JSON.stringify(process.env))" }, c))).not.toContain("secret-key");
    delete process.env.ANTHROPIC_API_KEY;
    await expect(files.runScriptTool.run({ language: "javascript", purpose: "fail", code: "throw new Error('boom')" }, c)).rejects.toThrow("boom");
    await expect(files.runScriptTool.run({ language: "javascript", purpose: "long", code: "await new Promise((r) => setTimeout(r, 20000))", seconds: 1 }, c)).rejects.toThrow("stopped");
  });
}, 20_000);

test("a conversation without a project has its folder; moved into a project, its files follow", async () => {
  const p = await folder("target");
  await writeFile(join(p.path, "a.md"), "theirs");
  run("INSERT INTO conversation (id, owner_id, screen, title) VALUES ('c9', 1, 'chat', 'Alone')");
  await as(async () => {
    const own = await projects.folderOfConversation("c9");
    expect(own.kind).toBe("scratch");
    await writeFile(join(own.path, "a.md"), "mine");
    await writeFile(join(own.path, "b.md"), "b");
    await projects.moveConversation("c9", p.id);
    expect(row<{ project_id: number }>("SELECT project_id FROM conversation WHERE id = 'c9'")!.project_id).toBe(p.id);
    expect(await readFile(join(p.path, "a.md"), "utf8")).toBe("theirs");
    expect(existsSync(join(p.path, "b.md"))).toBe(true);
    const { entries } = await projects.tree(p);
    expect(entries.length).toBe(3);
  });
});

test("documents: made with their names, shown in tabs; an analysis computes its queries on files", async () => {
  const p = await folder("docs");
  const c = context(p);
  const b = new ExcelJS.Workbook();
  b.addWorksheet("Costs").addRows([["Country", "Amount"], ["FR", 10], ["US", 30], ["FR", 5]]);
  await writeFile(join(p.path, "Budget.xlsx"), new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  await as(async () => {
    expect(String(await docs.createDocumentTool.run({ type: "presenter", name: "Review", text: "# Hello" }, c))).toContain("Review-presenter.md");
    expect(String(await docs.createDocumentTool.run({ type: "excel", name: "Plan" }, c))).toContain("Plan.xlsx");
    // The same name again: another file.
    expect(String(await docs.createDocumentTool.run({ type: "excel", name: "Plan" }, c))).not.toContain("shown: Plan.xlsx");
    expect(viewer.viewerOf(c).tabs[0].path).toBe("Review-presenter.md");
    expect(String(await analysis.queryFiles.run({ files: ["Budget.xlsx"] }, c))).toContain('"Country" text, "Amount" integer');
    const text = `# Costs\n\n<Query name="by" file="Budget.xlsx#Costs">\nSELECT Country, sum(Amount) AS Total FROM data GROUP BY 1 ORDER BY 2 DESC\n</Query>\n\n<Query name="g" file="Budget.xlsx" group="Country" values="Sum = sum(Amount)" totals />\n\n<Chart type="bar" query="by" x="Country" y="Total" />\n<Table query="g" />`;
    expect(String(await docs.createDocumentTool.run({ type: "analysis", name: "Costs", text }, c))).toContain("Costs.mdx");
    const said = String(await analysis.checkAnalysis.run({ path: "Costs.mdx" }, c));
    expect(said).toContain("No error.");
    expect(said).toContain("US | 30");
    expect(said).toContain("45");
    // Said: an unknown component, a missing column, a query that writes.
    expect(String(await files.writeFile.run({ path: "bad.mdx", text: "<Script>x</Script>" }, c))).toContain("not a component");
    await files.writeFile.run({ path: "bad2.mdx", text: text.replace('y="Total"', 'y="Nope"') }, c);
    expect(String(await analysis.checkAnalysis.run({ path: "bad2.mdx" }, c))).toContain('"Nope"');
    await expect(analysis.queryFiles.run({ files: ["Budget.xlsx"], sql: "DROP TABLE data" }, c)).rejects.toThrow();
    const out = String(await docs.exportDocumentTool.run({ path: "Costs.mdx" }, c));
    expect(out).toContain("Costs.xlsx");
    const back = new ExcelJS.Workbook();
    await back.xlsx.load((await readFile(join(p.path, "Costs.xlsx"))) as never);
    expect(back.worksheets.length).toBeGreaterThan(0);
  });
});
