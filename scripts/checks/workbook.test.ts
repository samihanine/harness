/** The Excel screen's engine and tools: an uploaded workbook changed in data, structure and formats, saved, undone. */
import { afterAll, expect, test } from "bun:test";
import ExcelJS from "exceljs";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-workbook-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const { row, run } = await import("../../server/db");
await import("../../server/elements/workbook");
const { createWorkbook, loadBook, sheetView, workbookFile } = await import("../../server/workbook/engine");
const tools = await import("../../src/tools/excel/excel");
const { deleteRow } = await import("../../server/routes/db");
const { asUser } = await import("../../server/db");
afterAll(() => rm(dir, { recursive: true, force: true }));
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A'), (2, 'b', 'B')");

/** A small sales file as a user would send it. */
async function salesFile() {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet("Sales");
  ws.addRows([["Region", "Q1", "Q2"], ["North", 120, 150], ["South", 90, 80], ["East", 200, 210]]);
  ws.getCell("A1").font = { bold: true };
  return new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer);
}

/** The file as Excel would open it. */
async function onDisk(id: number) {
  const b = new ExcelJS.Workbook();
  await b.xlsx.load((await readFile(workbookFile(id))) as never);
  return b;
}

test("data, formulas, structure and formats in one call; saved, read again, undone", async () => {
  const id = await createWorkbook("Sales 2026.xlsx", 1, await salesFile());
  expect(row<{ name: string }>("SELECT name FROM workbook WHERE id = ?", id)!.name).toBe("Sales 2026");
  const effects: string[] = [];
  const ctx: any = { userId: 1, scope: {}, item: { kind: "workbook", id }, writable: [{ kind: "workbook", id }], conversation: { id: "c", screen: "excel", asked: true, scratch: {} }, effect: (n: string) => effects.push(n), status: () => undefined, signal: new AbortController().signal };

  const outline = String(await tools.excelOutline.run({}, ctx));
  expect(outline).toContain('Sheet "Sales" — used A1:C4');
  expect(outline).toContain("A2=North");

  const said = String(await tools.editExcel.run({ operations: [
    { op: "set", cell: "D1", values: [["Total"]] },
    { op: "fill_formula", range: "D2:D4", formula: "=B2+C2" },
    { op: "set", cell: "A5", values: [["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)"]] },
    { op: "style", range: "A1:D1", style: { bold: true, fill: "#1F4E78", color: "#FFFFFF", border: { sides: "bottom", style: "medium" } } },
    { op: "style", range: "B2:D5", style: { number_format: "#,##0" } },
    { op: "insert_rows", at: 3, count: 1 },
    { op: "set", cell: "A3", values: [["West", 10, 20, "=B3+C3"]] },
    { op: "freeze", rows: 1 },
    { op: "filter", range: "A1:D5" },
    { op: "column_width", columns: "A:D", auto: true },
    { op: "conditional_format", range: "D2:D5", rule: { type: "color_scale" } },
    { op: "validation", range: "A2:A5", list: ["North", "South", "East", "West"] },
    { op: "add_sheet", name: "Copy", copy_of: "Sales" },
    { op: "rename_sheet", sheet: "Sales", name: "Sales data" },
    { op: "add_sheet", name: "Summary", position: 1 },
    { op: "set", sheet: "Summary", cell: "A1", values: [["Grand total", "='Sales data'!D6"]] },
    { op: "sort", sheet: "Copy", range: "A2:C4", by: "B", descending: true },
  ] }, ctx));
  expect(said).toContain("Saved (version 1)");
  expect(effects).toContain("workbook");

  const b = await onDisk(id);
  expect(b.worksheets.map((w) => w.name)).toEqual(["Summary", "Sales data", "Copy"]);
  const ws = b.getWorksheet("Sales data")!;
  expect(ws.getCell("D2").formula).toBe("B2+C2");
  // The total row moved down one with the inserted row, and its ranges grew with it.
  expect(ws.getCell("B6").formula).toBe("SUM(B2:B5)");
  expect(ws.getCell("D4").formula).toBe("B4+C4");
  expect(ws.getCell("A1").font.bold).toBe(true);
  expect((ws.getCell("A1").fill as ExcelJS.FillPattern).fgColor?.argb).toBe("FF1F4E78");
  expect(ws.getCell("B2").numFmt).toBe("#,##0");
  expect(ws.views[0]).toMatchObject({ state: "frozen", ySplit: 1 });
  expect(ws.getCell("A2").dataValidation.type).toBe("list");
  expect(b.getWorksheet("Summary")!.getCell("B1").formula).toBe("'Sales data'!D6");
  // The copy was sorted alone (rows 2 to 4: North 120, West 10, South 90).
  expect(["A2", "A3", "A4"].map((c) => b.getWorksheet("Copy")!.getCell(c).value)).toEqual(["North", "South", "West"]);
  expect(ws.getCell("A3").value).toBe("West");
  // Excel computes the formulas on opening.
  const JSZip = (await import("jszip")).default;
  expect(await (await JSZip.loadAsync(await readFile(workbookFile(id)))).file("xl/workbook.xml")!.async("string")).toContain('fullCalcOnLoad="1"');

  // Read back: ranges, styles, find.
  const read = String(await tools.readExcel.run({ ranges: ["'Sales data'!A1:D2"], styles: true, find: "West" }, ctx));
  expect(read).toContain("D2==B2+C2");
  expect(read).toContain("fill #1F4E78");
  expect(read).toContain('"Sales data"!A3=West');

  // A list with a wrong operation changes nothing.
  await expect(tools.editExcel.run({ operations: [{ op: "set", cell: "A1", values: [["Changed"]] }, { op: "delete_sheet", sheet: "Nope" }] }, ctx)).rejects.toThrow("Operation 2 (delete_sheet)");
  expect((await loadBook(id)).worksheets[0].getCell("A1").value).toBe("Grand total");
  expect(row<{ version: number }>("SELECT version FROM workbook WHERE id = ?", id)!.version).toBe(1);

  // The screen's view: values as their formats show them.
  const view = sheetView(await loadBook(id), "Sales data");
  expect(view.sheets.map((s) => s.name)).toEqual(["Summary", "Sales data", "Copy"]);
  expect(view.rows[0].cells[0]).toMatchObject({ v: "Region", s: { fontWeight: 700, background: "#1F4E78" } });
  expect(view.frozen).toEqual({ rows: 1, columns: 0 });

  // Undo: the uploaded file comes back.
  await tools.undoExcel.run({}, ctx);
  expect((await onDisk(id)).worksheets.map((w) => w.name)).toEqual(["Sales"]);
  expect((await loadBook(id)).worksheets.map((w) => w.name)).toEqual(["Sales"]);

  // Another conversation, another user: no change.
  await expect(tools.editExcel.run({ operations: [{ op: "clear", range: "A1" }] }, { ...ctx, writable: [] })).rejects.toThrow("cannot be changed");
  await expect(tools.excelOutline.run({}, { ...ctx, userId: 2 })).rejects.toThrow("not one of the user's");
});

test("made empty or from an attached file by the assistant; removed with its files", async () => {
  const ctx: any = { userId: 1, scope: {}, writable: [{ created: true, kinds: ["workbook"] }], conversation: { id: "c2", screen: "excel", asked: true, scratch: {} }, effect: () => undefined, status: () => undefined, signal: new AbortController().signal };
  run("INSERT INTO conversation (id, screen, title, owner_id) VALUES ('c2', 'excel', 'Budget', 1)");
  const said = String(await tools.createWorkbookTool.run({ name: "Budget" }, ctx));
  expect(said).toContain('"Budget" made');
  const id = ctx.item.id as number;
  await tools.editExcel.run({ operations: [{ op: "set", cell: "A1", values: [["Item", "Cost"], ["Rent", 1200]] }] }, ctx);
  expect((await onDisk(id)).worksheets[0].getCell("B2").value).toBe(1200);
  // SQL may rename it, not insert one; removing it removes its files.
  await asUser(1, () => deleteRow("workbook", String(id)));
  expect(await Bun.file(workbookFile(id)).exists()).toBe(false);
});
