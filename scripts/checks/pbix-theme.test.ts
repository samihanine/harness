import { expect, test } from "bun:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { blankPbix, pbixSummary, themedPbix } from "@server/pbi/pbix";
import { kindOf, readFile } from "@server/teams/attachments";

const utf16 = (text: string) => Uint8Array.from(Array.from(text).flatMap((c) => [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8]));

test("every .pbix gets the Dior theme as its custom theme, in the new and the old report format", async () => {
  const pbir = await JSZip.loadAsync(await blankPbix("11111111-1111-1111-1111-111111111111"));
  const report = JSON.parse(await pbir.file("Report/definition/report.json")!.async("string"));
  expect(report.themeCollection.customTheme).toMatchObject({ name: "Dior_Distribution_Dashboard.json", type: "RegisteredResources" });
  expect(report.resourcePackages.find((p: { type: string }) => p.type === "RegisteredResources").items).toContainEqual({ name: "Dior_Distribution_Dashboard.json", path: "Dior_Distribution_Dashboard.json", type: "CustomTheme" });
  expect(JSON.parse(await pbir.file("Report/StaticResources/RegisteredResources/Dior_Distribution_Dashboard.json")!.async("string")).name).toBe("Dior | Distribution Dashboard");
  // Applied twice: still one theme item.
  const again = await JSZip.loadAsync(await themedPbix(await blankPbix("x")));
  expect(JSON.parse(await again.file("Report/definition/report.json")!.async("string")).resourcePackages.flatMap((p: { items: { type: string }[] }) => p.items).filter((i: { type: string }) => i.type === "CustomTheme")).toHaveLength(1);

  const legacy = new JSZip();
  legacy.file("Report/Layout", utf16(JSON.stringify({ config: JSON.stringify({ themeCollection: { baseTheme: { name: "CY19SU12" }, customTheme: { name: "Old.json", type: 2 } } }), sections: [], resourcePackages: [{ resourcePackage: { name: "RegisteredResources", type: 1, items: [{ type: 201, path: "Old.json", name: "Old.json" }] } }] })));
  legacy.file("Report/StaticResources/RegisteredResources/Old.json", "{}");
  const out = await JSZip.loadAsync(await themedPbix(await legacy.generateAsync({ type: "uint8array" })));
  const layout = JSON.parse(new TextDecoder("utf-16le").decode(await out.file("Report/Layout")!.async("uint8array")));
  expect(JSON.parse(layout.config).themeCollection.customTheme.name).toBe("Dior_Distribution_Dashboard.json");
  expect(layout.resourcePackages[0].resourcePackage.items).toEqual([{ type: 201, path: "Dior_Distribution_Dashboard.json", name: "Dior_Distribution_Dashboard.json" }]);
  expect(out.file("Report/StaticResources/RegisteredResources/Old.json")).toBeNull();
});

test("files sent in the chat are read by kind: workbook cells, report pages", async () => {
  expect(["a.xlsx", "b.PBIX", "c.pptx", "d.gif", "e.png", "f.zip"].map(kindOf)).toEqual(["excel", "powerbi", "powerpoint", "gif", "image", undefined]);
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet("Sales");
  sheet.addRows([["Zone", "Revenue"], ["EU", 12], ["Asia", { formula: "A1", result: 30 }]]);
  const xlsx = new Uint8Array(await book.xlsx.writeBuffer());
  const read = await readFile({ name: "sales.xlsx", data: xlsx }, { rows: 2 });
  expect(read.text).toContain("Sales (3 rows × 2 columns)");
  expect(read.text).toContain("2\tEU\t12");
  expect(read.text).toContain("rows 1-2 of 3");
  const report = await readFile({ name: "r.pbix", data: await blankPbix("22222222-2222-2222-2222-222222222222") });
  expect(report.text).toContain("live-connected");
  expect((await pbixSummary(await blankPbix("x"))).pageList[0].name).toBe("Page 1");
  await expect(readFile({ name: "x.zip", data: new Uint8Array([1]) })).rejects.toThrow("cannot be read");
});
