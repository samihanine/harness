/** A sandbox: made outside the app, brought up to date without losing the user's changes, its documentation following the Library, its command line. */
import { afterAll, expect, test } from "bun:test";
import { existsSync, realpathSync } from "node:fs";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { parseFlags } from "../hub";

const dir = realpathSync(await mkdtemp(join(tmpdir(), "assistant-sandbox-")));
process.env.HUB_DATA_DIR = join(dir, "data");
process.env.HUB_DB = join(dir, "test.db");
const { asUser, run } = await import("../../server/db");
const { makeSandbox, REPO } = await import("../../server/sandbox/create");
const { syncDocumentation } = await import("../../server/sandbox/documentation");
const { argsOf, hubRun, sandboxApi, sandboxProject } = await import("../../server/sandbox/call");
const { sandboxText } = await import("../../server/sandbox/memory");
type HubLine = import("../../server/sandbox/call").HubLine;
type HubRequest = import("../../server/sandbox/call").HubRequest;
afterAll(() => rm(dir, { recursive: true, force: true }));
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");
run("INSERT INTO dataset (id, name, pbi_id, owner_id, public) VALUES (1, 'Sales', 'x1', 1, 0), (2, 'Other', 'x2', 2, 0), (3, 'HR', 'x3', 1, 0)");
run("INSERT INTO model_table (id, dataset_id, name) VALUES (1, 1, 'Sales')");
run("INSERT INTO measure (dataset_id, table_id, table_name, name, expression) VALUES (1, 1, 'Sales', 'Revenue', 'SUM(Sales[Amount])')");
run("INSERT INTO model_column (dataset_id, table_id, table_name, name, sample_values) VALUES (1, 1, 'Sales', 'Code', '=1+1')");
run("INSERT INTO resource (id, name, url, owner_id, public, markdown) VALUES (1, 'Guide', 'https://example.com/g', 1, 0, 'Hello')");

const folder = join(dir, "box");
const { project } = await asUser(1, () => makeSandbox(folder));
const text = (p: string) => readFile(join(folder, p), "utf8");
const call = async (req: Omit<HubRequest, "folder">) => {
  const lines: HubLine[] = [];
  await hubRun({ folder, ...req }, (l) => lines.push(l), new AbortController().signal);
  return lines.at(-1) as Extract<HubLine, { type: "result" }>;
};

test("never in the app's own folder, whose instructions its agent would read", async () => {
  await expect(asUser(1, () => makeSandbox(join(REPO, "sandbox")))).rejects.toThrow("app's own folder");
  expect(existsSync(join(REPO, "sandbox"))).toBe(false);
});

test("made again: the app's files follow it, the user's changes stay", async () => {
  await writeFile(join(folder, "AGENTS.md"), "Mine");
  await writeFile(join(folder, "memory", "MEMORY.md"), "Learned");
  await rm(join(folder, "CLAUDE.md"));
  const again = await asUser(1, () => makeSandbox(folder));
  expect(again.project.id).toBe(project.id);
  expect(again.kept).toEqual(["AGENTS.md"]);
  expect(again.written).toEqual(["CLAUDE.md"]);
  expect((await asUser(1, () => makeSandbox(folder))).kept).toEqual(["AGENTS.md"]);
  expect(await text("memory/MEMORY.md")).toBe("Learned");
  // In the app: its text and its memory, not the list of the commands.
  const inApp = await sandboxText(folder, "Rules\n## The tools\n- x");
  expect(inApp).toContain("Learned");
  expect(inApp).not.toContain("- x");
});

test("the documentation follows the Library: only what the user has and the project allows", async () => {
  expect(await text("documentation/models/sales-1/measures.md")).toContain("SUM(Sales[Amount])");
  // A spreadsheet opens it: a value is never a formula.
  expect(await text("documentation/models/sales-1/columns.csv")).toContain("'=1+1");
  expect(await text("documentation/INDEX.md")).not.toContain("Other");
  expect(await syncDocumentation(project)).toBe(0);
  run("UPDATE dataset SET name = 'Turnover' WHERE id = 1");
  await syncDocumentation(project);
  expect((await readdir(join(folder, "documentation/models"))).sort()).toEqual(["hr-3", "turnover-1"]);
  await syncDocumentation({ ...project, excluded: "dataset:3" });
  expect(await readdir(join(folder, "documentation/models"))).toEqual(["turnover-1"]);
  expect(await text("documentation/INDEX.md")).not.toContain("HR");
});

test("a call: the tool's result, kept in the logs; a deletion waits for the user's agreement", async () => {
  const r = await call({ op: "call", tool: "sql", flags: { statements: "SELECT name FROM dataset ORDER BY id" } });
  expect(r.isError).toBe(false);
  expect(r.text).toContain("Turnover");
  expect(r.text).not.toContain("Other");
  expect(JSON.parse(await text(r.log!))).toMatchObject({ by: "command", tool: "sql", ok: true, result: r.text });
  await writeFile(join(folder, "output", "a.txt"), "x");
  const no = await call({ op: "call", tool: "delete_files", args: { paths: ["output/a.txt"] } });
  expect(no).toMatchObject({ isError: true });
  expect(no.text).toContain("--yes");
  expect(existsSync(join(folder, "output/a.txt"))).toBe(true);
  expect((await call({ op: "call", tool: "delete_files", args: { paths: ["output/a.txt"] }, yes: true })).isError).toBe(false);
  expect((await call({ op: "call", tool: "undo_changes" })).isError).toBe(false);
  expect(existsSync(join(folder, "output/a.txt"))).toBe(true);
  expect((await call({ op: "call", tool: "sql", flags: { statement: "x" } })).text).toContain("has no --statement");
  expect((await call({ op: "call", tool: "delete_files", args: { paths: ["../data"] }, yes: true })).isError).toBe(true);
  for (const tool of ["run_script", "ask_user", "write_file"]) expect((await call({ op: "call", tool })).text).toContain(`No tool "${tool}"`);
  expect(() => sandboxProject(dir)).toThrow("bun run sandbox");
});

test("options typed in a terminal", () => {
  expect(parseFlags(["--dataset-id", "3", "--query-file", "q.dax", "--a=b=c", "--list", "x", "--list", "y", "--min", "-5", "--deep", "--yes"], (p) => `text of ${p}`)).toEqual({ flags: { dataset_id: "3", query: "text of q.dax", a: "b=c", list: ["x", "y"], min: "-5", deep: true }, args: undefined, yes: true });
  expect(parseFlags(["--args_file", "c.json"], () => '{"yes":1}').args).toEqual({ yes: 1 });
  expect(() => parseFlags(["query"])).toThrow("not an option");
  const schema = { properties: { n: { type: "integer" }, s: { type: "string" }, b: { type: "boolean" }, l: { type: "array", items: { type: "string" } }, o: { type: "array", items: { type: "object" } } } };
  expect(argsOf({ n: "3", s: "2026", b: "false", l: "a", o: '[{"x":1}]' }, schema)).toEqual({ n: 3, s: "2026", b: false, l: ["a"], o: [{ x: 1 }] });
  expect(() => argsOf({ o: "[{x:1}]" }, schema)).toThrow("not JSON");
});

test("the route takes JSON only, and streams the result", async () => {
  const post = (type: string) => { const url = new URL("http://127.0.0.1/api/sandbox/run"); return sandboxApi(new Request(url, { method: "POST", headers: { "Content-Type": type }, body: JSON.stringify({ folder, op: "help", tool: "run_dax" }) }), url); };
  expect((await post("text/plain")).status).toBe(415);
  const lines = (await (await post("application/json")).text()).trim().split("\n").map((l) => JSON.parse(l));
  expect(lines.at(-1).text).toContain("--query <string> (needed)");
});

test("the command line without the app running, from the sandbox's own script", async () => {
  await writeFile(join(folder, "scripts", "mine.ts"), 'import { hub } from "./hub"; console.log((await hub("sql", { statements: ["SELECT name FROM resource"] })).text);');
  const p = Bun.spawn([process.execPath, "scripts/mine.ts"], { cwd: folder, env: { ...process.env, HUB_LOCAL: "1" }, stdout: "pipe", stderr: "pipe" });
  const [out, err] = await Promise.all([new Response(p.stdout).text(), new Response(p.stderr).text()]);
  expect(err).toBe("");
  expect(out).toContain("Guide");
}, 30_000);
