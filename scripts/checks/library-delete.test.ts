/** Removing from the Library: a report, a semantic model or a slide goes with everything under it; only a model a report uses is kept. */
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
await import("../../server/elements/presentation");
const { deleteRow, writeSlidesText } = await import("../../server/routes/db");
afterAll(() => rm(dir, { recursive: true, force: true }));

run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");
const n = (table: string) => row<{ n: number }>(`SELECT count(*) AS n FROM ${table}`)!.n;

test("a report goes with its pages, visuals, fields and the slides' views of it (another user's too)", async () => {
  const dataset = row<{ id: number }>("INSERT INTO dataset (name, pbi_id, owner_id, public) VALUES ('M', 'd1', 1, 1) RETURNING id")!.id;
  const report = row<{ id: number }>("INSERT INTO report (name, kind, pbi_id, dataset_id, owner_id, public) VALUES ('R', 'library', 'r1', ?, 1, 1) RETURNING id", dataset)!.id;
  const page = row<{ id: number }>("INSERT INTO page (report_id, name, display_name) VALUES (?, 'p', 'P') RETURNING id", report)!.id;
  const visual = row<{ id: number }>("INSERT INTO visual (report_id, page_id, name, type) VALUES (?, ?, 'v', 'card') RETURNING id", report, page)!.id;
  run("INSERT INTO visual_field (report_id, visual_id, role, position, field) VALUES (?, ?, 'Values', 0, '[Sales]')", report, visual);
  const deck = row<{ id: number }>("INSERT INTO presentation (title, owner_id) VALUES ('D', 2) RETURNING id")!.id;
  const slide = row<{ id: number }>("INSERT INTO slide (presentation_id, position, markdown) VALUES (?, 0, '# A') RETURNING id", deck)!.id;
  run("INSERT INTO slide_visual (presentation_id, slide_id, report_id, page_name) VALUES (?, ?, ?, 'p')", deck, slide, report);

  // Another user cannot remove it.
  await expect(asUser(2, () => deleteRow("report", String(report)))).rejects.toThrow("Not allowed");
  // A model a report uses is kept.
  await expect(asUser(1, () => deleteRow("dataset", String(dataset)))).rejects.toThrow("used by report");
  await asUser(1, () => deleteRow("report", String(report)));
  expect([n("report"), n("page"), n("visual"), n("visual_field"), n("slide_visual"), n("slide")]).toEqual([0, 0, 0, 0, 0, 1]);
  // Then the model goes, with its tables.
  run("INSERT INTO model_table (dataset_id, name) VALUES (?, 'T')", dataset);
  await asUser(1, () => deleteRow("dataset", String(dataset)));
  expect([n("dataset"), n("model_table")]).toEqual([0, 0]);
});

test("a slide goes with its views and their filters", async () => {
  const report = row<{ id: number }>("INSERT INTO report (name, kind, pbi_id, owner_id, public) VALUES ('R2', 'library', 'r2', 1, 1) RETURNING id")!.id;
  const deck = row<{ id: number }>("INSERT INTO presentation (title, owner_id) VALUES ('D2', 1) RETURNING id")!.id;
  const slide = row<{ id: number }>("INSERT INTO slide (presentation_id, position, markdown) VALUES (?, 0, '# B') RETURNING id", deck)!.id;
  const view = row<{ id: number }>("INSERT INTO slide_visual (presentation_id, slide_id, report_id, page_name) VALUES (?, ?, ?, 'p') RETURNING id", deck, slide, report)!.id;
  run(`INSERT INTO slide_visual_filter (presentation_id, slide_visual_id, field, operator, "values") VALUES (?, ?, '''T''[C]', 'in', '["a"]')`, deck, view);
  await asUser(1, () => deleteRow("slide", String(slide)));
  // (the slide of the first test stays)
  expect([n("slide"), n("slide_visual"), n("slide_visual_filter")]).toEqual([1, 0, 0]);
});

test("the Content tab's markdown: a block per slide, kept on its slide; more blocks add slides, fewer remove the last", async () => {
  const deck = row<{ id: number }>("INSERT INTO presentation (title, owner_id) VALUES ('D3', 1) RETURNING id")!.id;
  const layout = row<{ id: number }>("INSERT INTO layout (key, name, owner_id, public, presentation_id) VALUES ('mine', 'Mine', 1, 0, ?) RETURNING id", deck)!.id;
  const first = row<{ id: number }>("INSERT INTO slide (presentation_id, position, layout_id, markdown) VALUES (?, 1, ?, '# One') RETURNING id", deck, layout)!.id;
  const texts = () => row<{ t: string }>("SELECT group_concat(markdown, '|') AS t FROM (SELECT markdown FROM slide WHERE presentation_id = ? ORDER BY position, id)", deck)!.t;
  await asUser(1, () => writeSlidesText(deck, "# One's\n\n---\n\n# Two\n---\n# Three\n---\n"));
  expect(texts()).toBe("# One's|# Two|# Three");
  expect(row<{ id: number }>("SELECT id FROM slide WHERE presentation_id = ? ORDER BY position, id", deck)!.id).toBe(first);
  expect(row<{ n: number }>("SELECT count(*) AS n FROM slide WHERE presentation_id = ? AND layout_id = ?", deck, layout)!.n).toBe(3);
  await asUser(1, () => writeSlidesText(deck, "# One"));
  expect(texts()).toBe("# One");
  await expect(asUser(2, () => writeSlidesText(deck, "x"))).rejects.toThrow("not yours");
  // The presentation removed: its layout stays, unlinked.
  await asUser(1, () => deleteRow("presentation", String(deck)));
  expect(row<{ p: number | null }>("SELECT presentation_id AS p FROM layout WHERE id = ?", layout)!.p).toBeNull();
});
