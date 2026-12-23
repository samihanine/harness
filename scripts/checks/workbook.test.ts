/**
 * The Excel files' engine: a workbook changed in data, structure and formats, and what ExcelJS does not write (charts,
 * pivot tables, sparklines, names) still there, following the rows, columns and sheets that moved.
 */
import { afterAll, expect, test } from "bun:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { changeBook, loadBook, sheetView, type Op } from "../../server/workbook/engine";
import { follow, type Step } from "../../server/workbook/refs";

const dir = await mkdtemp(join(tmpdir(), "assistant-workbook-"));
afterAll(() => rm(dir, { recursive: true, force: true }));

const read = async (file: string) => {
  const b = new ExcelJS.Workbook();
  await b.xlsx.load((await readFile(file)) as never);
  return b;
};
const partsOf = async (file: string) => {
  const zip = await JSZip.loadAsync(await readFile(file));
  return { zip, text: async (path: string) => (await zip.file(path)?.async("string")) ?? "", names: Object.keys(zip.files) };
};

test("references follow rows, columns, sheets; texts and names are left alone", () => {
  const rows: Step = { kind: "row", sheet: "Data", at: 3, by: 2 };
  expect(follow("SUM(A1:A5)+B3", rows, "Data")).toBe("SUM(A1:A7)+B5");
  expect(follow("SUM(Data!$A$1:$A$5)&\"A5\"", rows, "Other")).toBe("SUM(Data!$A$1:$A$7)&\"A5\"");
  expect(follow("A5+Data!A5+LOG10(A5)", rows, "Other")).toBe("A5+Data!A7+LOG10(A5)");
  const gone: Step = { kind: "row", sheet: "Data", at: 3, by: -2 };
  expect(follow("SUM(A1:A4)+A3+A9+SUM(A3:A4)", gone, "Data")).toBe("SUM(A1:A2)+#REF!+A7+SUM(#REF!)");
  expect(follow("SUM(B:D)+SUM(2:9)", { kind: "col", sheet: "Data", at: 3, by: -1 }, "Data")).toBe("SUM(B:C)+SUM(2:9)");
  expect(follow("Data!A1+'My data'!A1", { kind: "rename", from: "Data", to: "Raw data" })).toBe("'Raw data'!A1+'My data'!A1");
  expect(follow("SUM(Data!A1:A3)+1", { kind: "delete", sheet: "Data" })).toBe("SUM(#REF!)+1");
});

test("data, formulas, structure and formats in one call", async () => {
  const file = join(dir, "sales.xlsx");
  const b0 = new ExcelJS.Workbook();
  const s0 = b0.addWorksheet("Sales");
  s0.addRows([["Region", "Q1", "Q2"], ["North", 120, 150], ["South", 90, 80], ["East", 200, 210]]);
  s0.mergeCells("F3:G3");
  s0.getCell("F3").value = "note";
  await writeFile(file, new Uint8Array((await b0.xlsx.writeBuffer()) as ArrayBuffer));
  const ops: Op[] = [
    { op: "set", cell: "D1", values: [["Total"]] },
    { op: "fill_formula", range: "D2:D4", formula: "=B2+C2" },
    { op: "set", cell: "A5", values: [["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)"]] },
    { op: "style", range: "A1:D1", style: { bold: true, fill: "#1F4E78", color: "#FFFFFF" } },
    { op: "insert_rows", at: 3, count: 1 },
    { op: "set", cell: "A3", values: [["West", 10, 20, "=B3+C3"]] },
    { op: "freeze", rows: 1 },
    { op: "filter", range: "A1:D5" },
    { op: "conditional_format", range: "D2:D5", rule: { type: "color_scale" } },
    { op: "validation", range: "A2:A5", list: ["North", "South", "East", "West"] },
    { op: "add_sheet", name: "Copy", copy_of: "Sales" },
    { op: "rename_sheet", sheet: "Sales", name: "Sales data" },
    { op: "add_sheet", name: "Summary", position: 1 },
    { op: "set", sheet: "Summary", cell: "A1", values: [["Grand total", "='Sales data'!D6"]] },
    { op: "sort", sheet: "Copy", range: "A2:C4", by: "B", descending: true },
  ];
  await changeBook(file, ops);
  const b = await read(file);
  expect(b.worksheets.map((w) => w.name)).toEqual(["Summary", "Sales data", "Copy"]);
  const ws = b.getWorksheet("Sales data")!;
  expect(ws.getCell("B6").formula).toBe("SUM(B2:B5)");
  expect(ws.getCell("D4").formula).toBe("B4+C4");
  expect(ws.getCell("F4").isMerged).toBe(true);
  expect(ws.getCell("F3").isMerged).toBe(false);
  expect(ws.views[0]).toMatchObject({ state: "frozen", ySplit: 1 });
  expect(ws.getCell("A2").dataValidation.type).toBe("list");
  expect(b.getWorksheet("Summary")!.getCell("B1").formula).toBe("'Sales data'!D6");
  expect(await (await partsOf(file)).text("xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
  // A list with a wrong operation changes nothing.
  await expect(changeBook(file, [{ op: "set", cell: "A1", values: [["Changed"]] }, { op: "delete_sheet", sheet: "Nope" }])).rejects.toThrow("Operation 2 (delete_sheet)");
  expect((await loadBook(file)).worksheets[0].getCell("A1").value).toBe("Grand total");
  const view = sheetView(await loadBook(file), "Sales data");
  expect(view.rows[0].cells[0]).toMatchObject({ v: "Region", s: { fontWeight: 700, background: "#1F4E78" } });
});

test("a long sheet is shown by pages, its frozen header on each, merges cut by the page", async () => {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet("Long", { views: [{ state: "frozen", ySplit: 1, xSplit: 1 }] });
  for (let r = 1; r <= 875; r++) ws.addRow(Array.from({ length: 50 }, (_, c) => (r === 1 ? `H${c + 1}` : r * 100 + c + 1)));
  ws.mergeCells("B300:B302");
  const first = sheetView(b, "Long");
  expect(first).toMatchObject({ at: { row: 1, column: 1 }, total: { rows: 875, columns: 50 } });
  expect(first.rows.length).toBe(300);
  expect(first.rows[299].cells[1]).toMatchObject({ span: [1, 1] });
  const second = sheetView(b, "Long", { row: 301 });
  expect(second.rows.map((r) => r.n).slice(0, 3)).toEqual([1, 301, 302]);
  expect(second.rows[1].cells[1]).toMatchObject({ v: "30,002", span: [2, 1] });
  expect(second.rows[2].cells[1]).toBeNull();
  const last = sheetView(b, "Long", { row: 9999, column: 41 });
  expect(last.at).toEqual({ row: 601, column: 41 });
  expect(last.rows.at(-1)!.n).toBe(875);
  expect(last.columns.map((c) => c.name)).toEqual(["A", "AO", "AP", "AQ", "AR", "AS", "AT", "AU", "AV", "AW", "AX"]);
});

/** A workbook with a chart, a pivot table, a sparkline and names, written part by part as Excel does. */
async function richFile(file: string) {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet("Data");
  ws.addRows([["Region", "Sales"], ["North", 120], ["South", 90], ["East", 200]]);
  const p = b.addWorksheet("Pivot");
  p.addRows([[], [], ["Row Labels", "Sum of Sales"], ["East", 200], ["North", 120], ["South", 90], ["Grand Total", 410]]);
  const zip = await JSZip.loadAsync(new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  const get = (f: string) => zip.file(f)!.async("string");
  const pkg = "http://schemas.openxmlformats.org/package/2006/relationships", off = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rels = (list: [string, string, string][]) => `<?xml version="1.0"?><Relationships xmlns="${pkg}">${list.map(([id, t, to]) => `<Relationship Id="${id}" Type="${off}/${t}" Target="${to}"/>`).join("")}</Relationships>`;
  zip.file("xl/charts/chart1.xml", `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`);
  zip.file("xl/drawings/drawing1.xml", `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${off}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
  zip.file("xl/drawings/_rels/drawing1.xml.rels", rels([["rId1", "chart", "../charts/chart1.xml"]]));
  zip.file("xl/worksheets/_rels/sheet1.xml.rels", rels([["rId1", "drawing", "../drawings/drawing1.xml"]]));
  const spark = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!B2:B4</xm:f><xm:sqref>C4</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;
  zip.file("xl/worksheets/sheet1.xml", (await get("xl/worksheets/sheet1.xml")).replace("</worksheet>", `<drawing r:id="rId1"/>${spark}</worksheet>`));
  zip.file("xl/pivotCache/pivotCacheDefinition1.xml", `<?xml version="1.0"?><pivotCacheDefinition xmlns="${main}" xmlns:r="${off}" r:id="rId1" recordCount="3"><cacheSource type="worksheet"><worksheetSource ref="A1:B4" sheet="Data"/></cacheSource><cacheFields count="2"><cacheField name="Region" numFmtId="0"/><cacheField name="Sales" numFmtId="0"/></cacheFields></pivotCacheDefinition>`);
  zip.file("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", rels([["rId1", "pivotCacheRecords", "pivotCacheRecords1.xml"]]));
  zip.file("xl/pivotCache/pivotCacheRecords1.xml", `<?xml version="1.0"?><pivotCacheRecords xmlns="${main}" count="0"/>`);
  zip.file("xl/pivotTables/pivotTable1.xml", `<?xml version="1.0"?><pivotTableDefinition xmlns="${main}" name="PivotTable1" cacheId="7" dataCaption="Values"><location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><formats count="1"><format dxfId="0"/></formats></pivotTableDefinition>`);
  zip.file("xl/pivotTables/_rels/pivotTable1.xml.rels", rels([["rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml"]]));
  zip.file("xl/worksheets/_rels/sheet2.xml.rels", rels([["rId1", "pivotTable", "../pivotTables/pivotTable1.xml"]]));
  zip.file("xl/_rels/workbook.xml.rels", (await get("xl/_rels/workbook.xml.rels")).replace("</Relationships>", `<Relationship Id="rId90" Type="${off}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`));
  zip.file("xl/workbook.xml", (await get("xl/workbook.xml")).replace(/<calcPr[^>]*>/, (m) => `<definedNames><definedName name="Rate">0.2</definedName><definedName name="SalesRange">Data!$B$2:$B$4</definedName><definedName name="LastOne">OFFSET(Data!$B$1,COUNTA(Data!$B:$B)-1,0)</definedName></definedNames>${m}<pivotCaches><pivotCache cacheId="7" r:id="rId90"/></pivotCaches>`));
  zip.file("xl/styles.xml", (await get("xl/styles.xml")).replace(/<dxfs[^>]*\/>|<dxfs[^>]*>[\s\S]*?<\/dxfs>/, `<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>`));
  const ct = "application/vnd.openxmlformats-officedocument";
  zip.file("[Content_Types].xml", (await get("[Content_Types].xml")).replace("</Types>", `<Override PartName="/xl/charts/chart1.xml" ContentType="${ct}.drawingml.chart+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="${ct}.drawing+xml"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="${ct}.spreadsheetml.pivotTable+xml"/><Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="${ct}.spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="${ct}.spreadsheetml.pivotCacheRecords+xml"/></Types>`));
  await writeFile(file, await zip.generateAsync({ type: "uint8array" }));
}

test("charts, pivot tables, sparklines and names stay, and follow what moved (twice in a row)", async () => {
  const file = join(dir, "rich.xlsx");
  await richFile(file);
  await changeBook(file, [
    { op: "insert_rows", sheet: "Data", at: 3, count: 2 },
    { op: "set", sheet: "Data", cell: "A3", values: [["West", 10], ["Centre", 20]] },
    { op: "set", sheet: "Data", cell: "A7", values: [["Islands", 5]] },
    { op: "insert_rows", sheet: "Pivot", at: 1 },
    { op: "rename_sheet", sheet: "Data", name: "Raw data" },
    { op: "conditional_format", sheet: "Raw data", range: "B2:B7", rule: { type: "cell", operator: "greaterThan", values: [100], style: { fill: "#C6EFCE" } } },
  ]);
  await changeBook(file, [{ op: "set", sheet: "Raw data", cell: "B2", values: [[130]] }]);
  const p = await partsOf(file);
  const find = (re: RegExp) => p.names.filter((n) => re.test(n));
  // Each part once, with its content type.
  expect(find(/kept_kept/)).toHaveLength(0);
  expect(find(/charts\/[^/]*chart1\.xml$/)).toHaveLength(1);
  const chart = await p.text(find(/charts\/[^/]*chart1\.xml$/)[0]);
  expect(chart).toContain("'Raw data'!$B$2:$B$6");
  const drawing = await p.text(find(/drawings\/[^/]*drawing1\.xml$/)[0]);
  expect(drawing).toContain("<xdr:row>7</xdr:row>");
  const cache = await p.text(find(/pivotCacheDefinition1\.xml$/)[0]);
  expect(cache).toContain('refreshOnLoad="1"');
  expect(cache).toContain('sheet="Raw data"');
  // The rows inserted inside and the one written right under the source are taken.
  expect(cache).toContain('ref="A1:B7"');
  const pivot = await p.text(find(/pivotTable1\.xml$/)[0]);
  expect(pivot).toContain('ref="A4:B8"');
  // Its format still points at its own differential format (bold), after the conditional format's.
  const dxfs = [...(await p.text("xl/styles.xml")).match(/<dxfs[^>]*>([\s\S]*?)<\/dxfs>/)![1].matchAll(/<dxf>[\s\S]*?<\/dxf>/g)].map((m) => m[0]);
  expect(dxfs[Number(pivot.match(/dxfId="(\d+)"/)![1])]).toContain("<b/>");
  const workbook = await p.text("xl/workbook.xml");
  expect(workbook).toMatch(/<pivotCache cacheId="7" r:id="rIdKept\d+"\/>/);
  expect(workbook).toContain('<definedName name="Rate">0.2</definedName>');
  expect(workbook).toContain("'Raw data'!$B$2:$B$6");
  expect(workbook).toContain("OFFSET('Raw data'!$B$1,COUNTA('Raw data'!$B:$B)-1,0)");
  const sheet = await p.text("xl/worksheets/sheet1.xml");
  expect(sheet).toMatch(/<drawing [^>]*r:id=/);
  expect(sheet).toContain("<xm:f>'Raw data'!B2:B6</xm:f>");
  // Every link of the package leads to a part, and every part has a content type.
  const types = await p.text("[Content_Types].xml");
  for (const rels of p.names.filter((n) => n.endsWith(".rels"))) for (const [, target] of (await p.text(rels)).matchAll(/Target="(\/[^"]*)"/g)) expect(p.names).toContain(target.slice(1));
  for (const n of find(/kept_/).filter((n) => !n.endsWith(".rels"))) expect(types).toContain(`PartName="/${n}"`);
  expect(types.match(/PartName="([^"]*)"/g)!.length).toBe(new Set(types.match(/PartName="([^"]*)"/g)).size);
});
