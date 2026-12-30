/** Performance and audience: DAX Studio's command line (a stand-in for dscmd.exe), a page's times (a stand-in for Power BI), the usage metrics' queries. */
import { afterAll, expect, test } from "bun:test";
import { realpathSync } from "node:fs";
import { chmod, mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

const dir = realpathSync(await mkdtemp(join(tmpdir(), "assistant-perf-")));
process.env.HUB_DATA_DIR = join(dir, "data");
process.env.HUB_DB = join(dir, "test.db");
process.env.HUB_DSCMD = join(dir, "dscmd");
await mkdir(join(dir, "p"));

const CSV = `Sequence,Cache,TotalDuration_ms,FormulaEngineDuration_ms,StorageEngineDuration_ms,StorageEngineQueryCount,StorageEngineCpu_ms,TotalCpu_ms,VertipaqCacheMatches,RowCount,Error
1,Cold,100,25,75,3,150,170,0,12,
2,Cold,140,35,105,3,210,240,0,12,
3,Warm,20,20,0,3,0,20,3,12,

# Summary
Cache,Statistic,TotalDuration_ms,FormulaEngineDuration_ms,StorageEngineDuration_ms,StorageEngineQueryCount,VertipaqCacheMatches,RowCount
Cold,Average,120.0,30.0,90.0,3.0,0.0,12.0
`;
const vpax = new JSZip();
vpax.file("DaxVpaView.json", `\uFEFF${JSON.stringify({ Tables: [{ TableName: "Small", RowsCount: 5, TableSize: 1000 }, { TableName: "Sales", RowsCount: 1000, TableSize: 9_000_000 }], Columns: [{ TableName: "Sales", ColumnName: "Id", ColumnCardinality: 1000, TotalSize: 8_000_000, Encoding: "HASH", DataType: "String", IsReferenced: false }, { TableName: "Sales", ColumnName: "Amount", TotalSize: 900_000 }] })}`);
await writeFile(join(dir, "times.csv"), CSV);
await writeFile(join(dir, "model.vpax"), await vpax.generateAsync({ type: "uint8array" }));
// Writes what was asked and what it was given, as dscmd would write its file.
await writeFile(join(dir, "dscmd"), `#!${process.execPath}
import { copyFileSync, readFileSync, writeFileSync, existsSync } from "node:fs";
const a = process.argv.slice(2);
const q = a.includes("-f") ? readFileSync(a[a.indexOf("-f") + 1], "utf8") : "";
writeFileSync(${JSON.stringify(join(dir, "asked.json"))}, JSON.stringify({ args: a, query: q, quiet: process.env.DSCMD_NON_INTERACTIVE, token: process.env.DSCMD_PASSWORD }));
if (q.includes("BROKEN")) { console.log("Error: the syntax is wrong"); process.exit(1); }
if (q.includes("SLOW")) await new Promise((r) => setTimeout(r, 20000));
if (a[0] === "benchmark") { copyFileSync(${JSON.stringify(join(dir, "times.csv"))}, a[1]); console.log(q.includes("UNTRACED") ? "Trace unavailable" : "Done"); }
else if (a[0] === "vpax") copyFileSync(${JSON.stringify(join(dir, "model.vpax"))}, a[1]);
else if (q.includes("VIEW.COLUMNS")) writeFileSync(a[1], "[Table],[Name]\\r\\nReport views,ReportId\\r\\nReport views,Date\\r\\nReport views,UniqueUser\\r\\n");
else if (a[0] === "export") writeFileSync(a[2] + "/Sales.csv", "a");
else writeFileSync(a[1], "\\uFEFF'Report views'[Who],[Views]\\r\\n\\"a, b\\",3\\r\\n");
`);
await chmod(join(dir, "dscmd"), 0o755);
const asked = async () => JSON.parse(await readFile(join(dir, "asked.json"), "utf8")) as { args: string[]; query: string; quiet: string; token?: string };

const { asUser, run } = await import("../../server/db");
const { createProject } = await import("../../server/projects");
const ds = await import("../../server/pbi/dscmd");
const { drawReport, queriesOf } = await import("../../server/capture/performance");
const { closeBrowser, sharedBrowser } = await import("../../server/capture/browser");
const { usageQueries } = await import("../../server/pbi/audience");
const { reportAudience } = await import("../../src/tools/powerbi/audience");
const { daxPerformance, daxStudio, openingText } = await import("../../src/tools/powerbi/performance");
afterAll(async () => {
  await closeBrowser();
  await rm(dir, { recursive: true, force: true });
});
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A')");
const project = await asUser(1, () => createProject({ name: "P", path: join(dir, "p") }));
const ctx: any = { userId: 1, scope: {}, project, conversation: { id: "t", scratch: {} }, status: () => undefined, effect: () => undefined, signal: new AbortController().signal };
const use = (t: any, a: any) => asUser(1, () => t.run(t.args.parse(a), ctx)) as Promise<string>;
const desktop = "Sales.pbix";

test("a query's server timings: averages by cache, shares of the engines, the summary left out", async () => {
  expect(ds.timingsOf(CSV)).toHaveLength(3);
  const text = await use(daxPerformance, { desktop, queries: [{ name: "V1", query: 'EVALUATE ROW("a, \\"b\\"", 1)' }], cold: 2, warm: 1 });
  expect(text).toContain("Cold (2 runs): total 120 ms (100 ms – 140 ms) | FE 30 ms (25 %) | SE 90 ms (75 %) | SE queries 3, from its cache 0 | SE CPU 180 ms (parallelism ×2.0) | 12 rows");
  expect(text).toContain("Warm (1 runs): total 20 ms | FE 20 ms (100 %)");
  const a = await asked();
  expect(a.args.slice(-2)).toEqual(["-s", desktop]);
  expect(a.query).toContain('ROW("a, \\"b\\""');
  expect(a.quiet).toBe("1");
  expect(await use(daxPerformance, { desktop, queries: [{ query: "EVALUATE {1} // UNTRACED" }] })).toContain("Only the whole time");
});

test("a failure of DAX Studio is said, a stopped one ends at once", async () => {
  await expect(use(daxPerformance, { desktop, queries: [{ query: "BROKEN" }] })).rejects.toThrow("the syntax is wrong");
  const t = Date.now();
  await expect(ds.benchmark({ desktop }, "SLOW", { cold: 1, warm: 0, signal: AbortSignal.timeout(300) })).rejects.toThrow("was stopped");
  expect(Date.now() - t).toBeLessThan(5000);
});

test("the size of a model, exports, and the rows read through XMLA", async () => {
  const size = await use(daxStudio, { action: "model_size", desktop });
  expect(size).toContain("Sales | 9.0 MB");
  expect(size.indexOf("Sales |")).toBeLessThan(size.indexOf("Small |"));
  expect(size).toContain("Used by nothing in the model (reports may still use them) — 8.0 MB: 'Sales'[Id]");
  expect(await use(daxStudio, { action: "export_query", desktop, query: "EVALUATE Sales", path: "output/s.csv" })).toContain("output/s.csv");
  expect(await use(daxStudio, { action: "export_tables", desktop, tables: ["A, B", 'C "d"'] })).toContain("output/tables/Sales.csv");
  expect((await asked()).args).toContain('A,, B,C "d"');
  expect(await ds.xmlaRows({ desktop }, "EVALUATE X")).toEqual([{ Who: "a, b", Views: "3" }]);
});

test("the queries of the usage metrics follow the tables and columns the model has", () => {
  const col = (table: string, ...names: string[]) => names.map((name) => ({ table, name }));
  const schema = { columns: [...col("Report views", "ReportId", "Date", "UserKey", "ConsumptionMethod"), ...col("Users", "UserKey", "UniqueUser"), ...col("Report page views", "ReportId", "SectionId", "Date"), ...col("Report pages", "SectionId", "SectionName")], measures: ["Report views"] };
  const { queries, missing } = usageQueries(schema, { report: "abc", days: 7, parts: ["total", "users", "pages", "how", "opening"] });
  const q = Object.fromEntries(queries.map((x) => [x.part, x.query]));
  expect(q.total).toContain(`TREATAS({"abc"}, 'Report views'[ReportId])`);
  expect(q.total).toContain("TODAY() - 7");
  expect(q.total).toContain(`DISTINCTCOUNT('Report views'[UserKey])`);
  expect(q.users).toContain("SUMMARIZECOLUMNS('Users'[UniqueUser], TREATAS");
  expect(q.pages).toContain("'Report pages'[SectionName], 'Report page views'[SectionId]");
  expect(q.how).toContain("[ConsumptionMethod]");
  expect(missing).toEqual(["opening times"]);
  // Without the report's column, the figures would be every report's: not given.
  expect(usageQueries({ columns: col("Report views", "Date"), measures: [] }, { report: "abc", days: 7, parts: ["total"] }).missing).toEqual(["views"]);
});

test("the audience of a report: the usage model through XMLA when the API refuses it, and who has access", async () => {
  run("INSERT INTO ms_token (user_id, refresh_token) VALUES (1, 'r')");
  run("INSERT INTO report (id, name, kind, owner_id, public, pbi_id, workspace_id) VALUES (1, 'Sales', 'library', 1, 0, 'rep-1', 'ws-1'), (2, 'App', 'library', 1, 0, 'rep-2', NULL)");
  const real = globalThis.fetch;
  let usage = [{ id: "usage-1", name: "Usage Metrics Report" }];
  globalThis.fetch = (async (input: any) => {
    const u = decodeURIComponent(String(input));
    const json = (b: unknown, status = 200) => Response.json(b, { status });
    if (u.includes("login.microsoftonline.com")) return json({ access_token: "secret-token", expires_in: 3600 });
    if (u.endsWith("/groups/ws-1/datasets")) return json({ value: usage });
    if (u.includes("/groups?$filter=id eq 'ws-1'")) return json({ value: [{ name: "Team A" }] });
    if (u.endsWith("/groups/ws-1/datasets/usage-1")) return json({ name: "Usage Metrics Report" });
    if (u.includes("/groups/ws-1/users")) return json({ value: [{ displayName: "Ann", emailAddress: "ann@example.com", groupUserAccessRight: "Member", principalType: "User" }] });
    if (u.includes("/admin/")) return json({ error: { message: "Forbidden" } }, 403);
    return json({ error: { message: "Not supported for this model" } }, 400);
  }) as typeof fetch;
  try {
    const text = await use(reportAudience, { report_id: 1, show: ["total", "opening"], access: true });
    expect(text).toContain("workspace | User | Ann | ann@example.com | Member");
    expect(text).toContain("need a Fabric administrator");
    expect(text).toContain("a, b");
    expect(text).toContain("Not found in this workspace's usage model: opening times.");
    const a = await asked();
    expect(a.args.slice(-4)).toEqual(["-s", "powerbi://api.powerbi.com/v1.0/myorg/Team A", "-d", "Usage Metrics Report"]);
    expect(a.query).toContain(`TREATAS({"rep-1"}, 'Report views'[ReportId])`);
    // The sign-in never shows on the command line.
    expect(a.token).toBe("secret-token");
    expect(JSON.stringify(a.args)).not.toContain("secret-token");
    usage = [];
    await expect(use(reportAudience, { report_id: 1 })).rejects.toThrow("View usage metrics report once");
    await expect(use(reportAudience, { report_id: 2 })).rejects.toThrow("workspace is not known");
  } finally {
    globalThis.fetch = real;
  }
});

test("a page's times: each visual's, the one never drawn, its queries and their time on the model", async () => {
  const page = await (await sharedBrowser()).newPage();
  await page.setContent("<div id=r></div>");
  await page.evaluate(() => {
    const on: Record<string, (e: any) => void> = {};
    const visual = (name: string, type: string) => ({ name, type, title: name, layout: {} });
    const w = window as any;
    w["powerbi-client"] = { models: { TokenType: {}, Permissions: {}, ViewMode: {}, LayoutType: {}, DisplayOption: {} } };
    w.powerbi = {
      embed: () => {
        setTimeout(() => on.loaded({}), 50);
        setTimeout(() => on.visualRendered({ detail: { name: "fast" } }), 150);
        setTimeout(() => on.visualRendered({ detail: { name: "slow" } }), 600);
        setTimeout(() => on.rendered({}), 650);
        return { on: (n: string, f: any) => (on[n] = f), getPages: async () => [{ isActive: true, name: "p1", displayName: "Overview", getVisuals: async () => [visual("fast", "card"), visual("slow", "tableEx"), visual("never", "map"), visual("box", "shape")] }] };
      },
    };
  });
  const d = await drawReport(page, { id: "x", url: "x", token: "x" });
  await page.close();
  const at = Object.fromEntries(d.visuals.map((v) => [v.name, v.at]));
  expect(Object.keys(at)).toEqual(["fast", "slow", "never"]);
  expect(at.slow!).toBeGreaterThan(at.fast! + 300);
  expect(at.never).toBeUndefined();
  const [q] = queriesOf(
    JSON.stringify({ queries: [{ ApplicationContext: JSON.stringify({ Sources: [{ VisualId: "slow" }] }) }] }),
    JSON.stringify({ results: [{ result: { data: { metrics: { Events: [{ Name: "Execute Semantic Query", Start: "2026-01-01T00:00:00.000Z", End: "2026-01-01T00:00:00.500Z" }, { Name: "Execute DAX Query", Start: "2026-01-01T00:00:00.100Z", End: "2026-01-01T00:00:00.400Z" }] } } } }] }), 100, 450, 10);
  expect(q).toMatchObject({ visual: "slow", ms: 450, dax: 300 });
  const { t0: _t0, ...rest } = d;
  const text = openingText([{ ...rest, queries: [q], visuals: rest.visuals.map((v) => ({ ...v, queries: v.name === "slow" ? 1 : 0, ...(v.name === "slow" ? { wait: 450, dax: 300 } : {}) })) }]);
  expect(text).toMatch(/tableEx "slow" \(slow\) \| 0\.\d+ s \| 0\.\d+ s \| 1, 0\.45 s, 0\.30 s/);
  expect(text).toContain('NOT DRAWN within 60 s: map "never"');
});
