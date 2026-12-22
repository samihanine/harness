/** Removing from the Library: a report or a semantic model goes with everything under it; only a model a report uses is kept. */
import { afterAll, expect, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-delete-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const { asUser, row, run } = await import("../../server/db");
await import("../../server/elements/report");
await import("../../server/elements/library");
const { deleteRow } = await import("../../server/routes/db");
afterAll(() => rm(dir, { recursive: true, force: true }));

run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");
const n = (table: string) => row<{ n: number }>(`SELECT count(*) AS n FROM ${table}`)!.n;

test("a report goes with its pages, visuals and fields; another user cannot remove it", async () => {
  const dataset = row<{ id: number }>("INSERT INTO dataset (name, pbi_id, owner_id, public) VALUES ('M', 'd1', 1, 1) RETURNING id")!.id;
  const report = row<{ id: number }>("INSERT INTO report (name, kind, pbi_id, dataset_id, owner_id, public) VALUES ('R', 'library', 'r1', ?, 1, 1) RETURNING id", dataset)!.id;
  const page = row<{ id: number }>("INSERT INTO page (report_id, name, display_name) VALUES (?, 'p', 'P') RETURNING id", report)!.id;
  const visual = row<{ id: number }>("INSERT INTO visual (report_id, page_id, name, type) VALUES (?, ?, 'v', 'card') RETURNING id", report, page)!.id;
  run("INSERT INTO visual_field (report_id, visual_id, role, position, field) VALUES (?, ?, 'Values', 0, '[Sales]')", report, visual);

  // Another user cannot remove it.
  await expect(asUser(2, () => deleteRow("report", String(report)))).rejects.toThrow("Not allowed");
  // A model a report uses is kept.
  await expect(asUser(1, () => deleteRow("dataset", String(dataset)))).rejects.toThrow("used by report");
  await asUser(1, () => deleteRow("report", String(report)));
  expect([n("report"), n("page"), n("visual"), n("visual_field")]).toEqual([0, 0, 0, 0]);
  // Then the model goes, with its tables.
  run("INSERT INTO model_table (dataset_id, name) VALUES (?, 'T')", dataset);
  await asUser(1, () => deleteRow("dataset", String(dataset)));
  expect([n("dataset"), n("model_table")]).toEqual([0, 0]);
});
