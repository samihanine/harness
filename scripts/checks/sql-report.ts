/**
 * The AI's SQL on a Builder report, without Power BI: a sample .pbix becomes rows, statements change them (title,
 * format, a new visual with fields, a filter, a bookmark), the definition generated from the rows says each change;
 * wrong names and other reports are refused; undo puts the rows back.
 *   bun scripts/checks/sql-report.ts [file.pbix]
 */
import { rmSync } from "node:fs";
const file = `${process.env.TMPDIR ?? "/tmp"}/assistant-check-${process.pid}.db`;
process.env.HUB_DB = file;
const { sqlite, run } = await import("@server/db");
const { runSql, resultText, undoBatch } = await import("@server/db/sql");
const { writeReportRows } = await import("@server/library/reports");
const { project } = await import("@server/pbi/rows");
const { pbixParts } = await import("@server/pbi/pbix");
const { isLegacy, legacyToPbir } = await import("@server/pbi/legacy");
const { partText } = await import("@server/pbi/definitions");
const { reportDefinition } = await import("@server/elements/report");

let failed = 0;
const ok = (cond: unknown, label: string) => (console.log(`${cond ? "ok  " : "FAIL"} ${label}`), cond || failed++);
try {
  const path = process.argv[2] ?? ".local/thin.pbix";
  let parts = await pbixParts(new Uint8Array(await Bun.file(path).arrayBuffer()));
  if (isLegacy(parts)) parts = legacyToPbir(parts).parts;
  run("INSERT INTO user (id, account, name) VALUES (1, 'a@b.c', 'A'), (2, 'd@e.f', 'D')");
  const rid = sqlite.query<{ id: number }, []>("INSERT INTO report (name, kind, detail, owner_id, public) VALUES ('Sample', 'pbix', 'definition', 1, 0) RETURNING id").get()!.id;
  const other = sqlite.query<{ id: number }, []>("INSERT INTO report (name, kind, detail, owner_id, public) VALUES ('Other', 'pbix', 'definition', 1, 0) RETURNING id").get()!.id;
  writeReportRows(rid, project(parts));
  const as = (statements: string[], writable = [{ kind: "report" as const, id: rid }], userId = 1) => runSql(statements, { userId, writable, conversationId: "c1" });
  const def = () => reportDefinition(rid).parts.map((p) => ({ path: p.path, text: partText(p) }));

  const read = await as(["SELECT id, type, title FROM visual WHERE report_id = " + rid + " LIMIT 5", "SELECT count(*) AS n FROM page"]);
  console.log(resultText(read));
  const v = sqlite.query<{ id: number }, [number]>("SELECT id FROM visual WHERE report_id = ? AND type IN ('treemap', 'clusteredColumnChart', 'lineChart', 'pieChart', 'donutChart') LIMIT 1").get(rid)!;
  const t0 = performance.now();
  const r1 = await as([`UPDATE visual SET title = 'Revenue by month' WHERE id = ${v.id}`, `INSERT INTO visual_property (report_id, visual_id, container, object, property, value) VALUES (${rid}, ${v.id}, 'frame', 'title', 'fontSize', '16')`]);
  console.log(resultText(r1), `(${Math.round(performance.now() - t0)} ms)`);
  const vj = def().find((p) => p.text.includes("Revenue by month"));
  ok(vj && vj.text.includes('"fontSize"'), "title and its size written in the visual's file");

  const page = sqlite.query<{ id: number; name: string }, [number]>("SELECT id, name FROM page WHERE report_id = ? ORDER BY position LIMIT 1").get(rid)!;
  const field = sqlite.query<{ field: string }, [number]>("SELECT field FROM visual_field WHERE report_id = ? AND field LIKE '''%' LIMIT 1").get(rid)?.field ?? "'Date'[Year]";
  const r2 = await as([
    `INSERT INTO visual (report_id, page_id, type, title, x, y, width, height) VALUES (${rid}, ${page.id}, 'clusteredColumnChart', 'New chart', 20, 400, 600, 300)`,
    `INSERT INTO visual_field (report_id, visual_id, role, position, field) VALUES (${rid}, (SELECT max(id) FROM visual), 'Category', 0, '${field.replace(/'/g, "''")}')`,
    `INSERT INTO filter (report_id, page_id, field, operator, "values") VALUES (${rid}, ${page.id}, '${field.replace(/'/g, "''")}', 'in', '["2024"]')`,
    `INSERT INTO bookmark (report_id, display_name, page_name, hidden_visuals) VALUES (${rid}, 'Without chart', '${page.name}', (SELECT name FROM visual WHERE title = 'New chart'))`,
  ]);
  console.log(resultText(r2));
  const files = def();
  ok(files.some((p) => p.text.includes("New chart") && p.text.includes("clusteredColumnChart")), "new visual written");
  ok(files.some((p) => p.path === `definition/pages/${page.name}/page.json` && p.text.includes("2024")), "page filter written");
  ok(files.some((p) => p.path.endsWith(".bookmark.json") && p.text.includes("Without chart") && p.text.includes('"hidden"')), "bookmark hiding the visual written");

  const bad = await as([`INSERT INTO visual_property (report_id, visual_id, container, object, property, value) VALUES (${rid}, (SELECT id FROM visual WHERE title = 'New chart'), 'visual', 'legend', 'fontSise', '12')`]).catch((e) => e.message);
  console.log(bad);
  ok(typeof bad === "string" && /did you mean fontSize/.test(bad), "a wrong property name refused with the right one");
  const outside = await as([`UPDATE report SET name = 'x' WHERE id = ${other}`]).catch((e) => e.message);
  ok(typeof outside === "string" && /cannot change here/.test(outside), "another report refused");
  const notMine = await as([`SELECT count(*) AS n FROM visual WHERE report_id = ${rid}`], [], 2);
  ok(notMine.results[0].rows![0].n === 0, "another user does not see a private report");
  const sealed = await as(["SELECT * FROM ms_token"]).then(resultText).catch((e) => e.message);
  ok(/no rows|No table/i.test(sealed), "tokens are not readable");

  undoBatch(r2.batch!);
  ok(!def().some((p) => p.text.includes("New chart")), "undo removed the new visual");
} finally {
  sqlite.close();
  for (const s of ["", "-wal", "-shm"]) rmSync(file + s, { force: true });
}
process.exit(failed ? 1 : 0);
