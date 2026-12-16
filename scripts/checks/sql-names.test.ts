/** Names the AI often gets wrong: the filter column "values" written bare, a measure written 'Table'[Measure] in a visual. */
import { afterAll, expect, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-sql-names-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const { quoteValues } = await import("../../server/db/sql");
const { visualQuery } = await import("../../src/tools/powerbi/visual-data");
const { row, run } = await import("../../server/db");
afterAll(() => rm(dir, { recursive: true, force: true }));

test("the column values is quoted where it is a name, never the keyword nor a string", () => {
  expect(quoteValues("SELECT f.field, f.values FROM filter f")).toBe('SELECT f.field, f."values" FROM filter f');
  expect(quoteValues("SELECT field, operator, values FROM filter WHERE report_id = 5")).toBe('SELECT field, operator, "values" FROM filter WHERE report_id = 5');
  expect(quoteValues("INSERT INTO filter (field, values) VALUES ('a', 'values, x')")).toBe(`INSERT INTO filter (field, "values") VALUES ('a', 'values, x')`);
  expect(quoteValues("SELECT * FROM filter WHERE values LIKE '%a%'")).toBe(`SELECT * FROM filter WHERE "values" LIKE '%a%'`);
});

test("a visual's measure written as 'Table'[Measure] is a value of the query, not a group", () => {
  const dataset = row<{ id: number }>("INSERT INTO dataset (name, pbi_id) VALUES ('M', 'd1') RETURNING id")!.id;
  const table = row<{ id: number }>("INSERT INTO model_table (dataset_id, name) VALUES (?, 'Mesures') RETURNING id", dataset)!.id;
  run("INSERT INTO measure (dataset_id, table_id, table_name, name) VALUES (?, ?, 'Mesures', 'Sales Last Week')", dataset, table);
  const report = row<{ id: number }>("INSERT INTO report (name, kind, pbi_id, dataset_id) VALUES ('R', 'library', 'r1', ?) RETURNING id", dataset)!.id;
  const page = row<{ id: number }>("INSERT INTO page (report_id, name, display_name) VALUES (?, 'p', 'P') RETURNING id", report)!.id;
  const visual = row<{ id: number }>("INSERT INTO visual (report_id, page_id, name, type) VALUES (?, ?, 'v', 'pivotTable') RETURNING id", report, page)!.id;
  run("INSERT INTO visual_field (report_id, visual_id, role, position, field) VALUES (?, ?, 'Rows', 0, '''Zone''[ZoneDescription]'), (?, ?, 'Values', 0, '''Mesures''[Sales Last Week]')", report, visual, report, visual);
  const { query } = visualQuery(report, visual, [], 50);
  expect(query).toContain("SUMMARIZECOLUMNS('Zone'[ZoneDescription], \"Sales Last Week\", [Sales Last Week])");
});
