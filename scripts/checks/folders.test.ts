/**
 * Builder reports as folders of PBIR files, without Power BI: the server's folders and their snapshots (only changed
 * files read again), JSON patches, the model definition.pbir points to, a new report's files, the outline, the checks
 * of a write, the AI's tools on a server folder, the .pbix made from a folder, and the browser's folder functions on a
 * fake folder.
 */
import { afterAll, expect, mock, test } from "bun:test";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

const dir = await mkdtemp(join(tmpdir(), "assistant-folders-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
// No Microsoft here: every call to Power BI fails (the previews in the background fail quietly).
const real = await import("../../server/ms/api");
mock.module("../../server/ms/api", () => ({ ...real, pbi: async () => Promise.reject(new Error("offline")), request: async () => Promise.reject(new Error("offline")) }));
const { serverStore, snapshot } = await import("../../server/folders/store");
const { applyPatch, checkFolder, outline, pointerOf } = await import("../../server/folders/outline");
const { modelOfPbir, newReportFiles, createServerReport, folderReport, folderFiles } = await import("../../server/folders/report");
const { folderPbix, pbixParts } = await import("../../server/pbi/pbix");
const { buildVisual } = await import("../../server/pbi/visual-spec");
const { asUser, row, run } = await import("../../server/db");
const tools = await import("../../src/tools/folder/report-files");
afterAll(() => rm(dir, { recursive: true, force: true }));

const DATASET = "d3e1343d-5fd1-4fb2-97f7-574488187ef6";
const model = { source: "info" as const, tables: [{ name: "Sales", columns: [{ name: "Country", type: "string" }, { name: "Amount", type: "double" }], measures: [{ name: "Total Sales" }], hierarchies: [] }], relationships: [], roles: [], warnings: [], readAt: "" };

test("a server folder is read whole once, then only its changed files", async () => {
  const root = join(dir, "snap");
  const store = serverStore(root);
  await store.write([{ path: "definition/report.json", text: "{}" }, { path: "definition/pages/pages.json", text: '{"pageOrder":[]}' }, { path: "StaticResources/a.png", base64: "AAEC" }, { path: ".pbi/localSettings.json", text: "{}" }]);
  const reads: string[][] = [];
  const counted = { ...store, read: (paths: string[]) => (reads.push(paths), store.read(paths)) };
  const first = await snapshot(901, counted);
  expect(first.map((f) => f.path)).toEqual(["definition/pages/pages.json", "definition/report.json", "StaticResources/a.png"]);
  expect(first.find((f) => f.path.endsWith(".png"))!.base64).toBe("AAEC");
  await new Promise((r) => setTimeout(r, 15));
  await writeFile(join(root, "definition", "report.json"), '{"a":1}');
  const second = await snapshot(901, counted);
  expect(reads[1]).toEqual(["definition/report.json"]);
  expect(second.find((f) => f.path === "definition/report.json")!.text).toBe('{"a":1}');
  await store.remove(["StaticResources/a.png"]);
  expect((await snapshot(901, counted)).length).toBe(2);
  expect(() => serverStore(root).read(["../x"])).toThrow();
});

test("JSON patches: set (parents made), merge, append, remove; a pointer reads a part", () => {
  const doc = { position: { x: 1, y: 2 }, visual: { objects: { legend: [{ properties: {} }] } } };
  const out = applyPatch(doc, [
    { op: "set", pointer: "/position/x", value: 40 },
    { op: "set", pointer: "/visual/visualContainerObjects/title/0/properties/show", value: true },
    { op: "merge", pointer: "/position", value: { width: 300 } },
    { op: "append", pointer: "/visual/objects/legend", value: { selector: { id: "x" } } },
    { op: "remove", pointer: "/position/y" },
  ]);
  expect(out.position).toEqual({ x: 40, width: 300 });
  expect(out.visual.visualContainerObjects.title[0].properties.show).toBe(true);
  expect(out.visual.objects.legend.length).toBe(2);
  expect(doc.position.x).toBe(1); // the original is untouched
  expect(pointerOf(out, "/visual/objects/legend/1/selector/id")).toBe("x");
});

test("the model of definition.pbir: by its service id, its catalog, or a local folder", () => {
  expect(modelOfPbir(JSON.stringify({ version: "4.0", datasetReference: { byConnection: { connectionString: `Data Source="powerbi://api.powerbi.com/v1.0/myorg/WS";initial catalog=Sales;semanticmodelid=${DATASET.toUpperCase()}` } } })).pbiId).toBe(DATASET);
  expect(modelOfPbir(JSON.stringify({ version: "1.0", datasetReference: { byConnection: { pbiModelDatabaseName: DATASET } } })).pbiId).toBe(DATASET);
  expect(modelOfPbir(JSON.stringify({ datasetReference: { byConnection: { connectionString: `Data Source=pbiazure://api.powerbi.com;Initial Catalog=${DATASET};Integrated Security=ClaimsToken` } } })).pbiId).toBe(DATASET);
  expect(modelOfPbir(JSON.stringify({ datasetReference: { byPath: { path: "../Sales.SemanticModel" } } }))).toEqual({ path: "../Sales.SemanticModel" });
  expect(modelOfPbir("not json")).toEqual({});
});

test("a new report's files: a blank page, live-connected, its .pbip next to it; outline and checks", async () => {
  const made = await newReportFiles("Sales: 2025", { pbi_id: DATASET, name: "Sales", workspace_id: null });
  expect(made.folder).toBe("Sales_ 2025.Report");
  expect(JSON.parse(made.pbip.text!).artifacts[0].report.path).toBe(made.folder);
  expect(modelOfPbir(made.files.find((f) => f.path === "definition.pbir")!.text).pbiId).toBe(DATASET);
  const text = outline(made.files, { name: "Sales" });
  expect(text).toContain('Page "Page 1"');
  expect(text).toContain("1 page(s), 0 visual(s)");

  const pageDir = made.files.find((f) => f.path.endsWith("/page.json"))!.path.replace("/page.json", "");
  const visual = (name: string, fields: Record<string, string[]>, x = 20) => ({ path: `${pageDir}/visuals/${name}/visual.json`, text: JSON.stringify(buildVisual({ type: "clusteredColumnChart", x, y: 20, width: 400, height: 300, fields }, name, 1000, model, [])) });
  const good = visual("aaaaaaaaaaaaaaaaaaaa", { Category: ["'Sales'[Country]"], Y: ["[Total Sales]"] });
  const ctx = { model, visualTypes: new Set(["clusteredColumnChart"]) };
  expect(checkFolder([...made.files, good], [good.path], ctx).errors).toEqual([]);
  // A field the model does not have, a name that is not its folder's, two visuals over each other.
  const bad = { ...good, text: good.text!.replace('"Property":"Country"', '"Property":"Contry"') };
  expect(checkFolder([...made.files, bad], [bad.path], ctx).errors.join()).toContain("no column [Contry] in table 'Sales'");
  const renamed = { path: `${pageDir}/visuals/bbbbbbbbbbbbbbbbbbbb/visual.json`, text: good.text };
  expect(checkFolder([...made.files, renamed], [renamed.path], ctx).errors.join()).toContain("must be its folder's name");
  const other = visual("cccccccccccccccccccc", { Category: ["'Sales'[Country]"] }, 100);
  expect(checkFolder([...made.files, good, other], [other.path], ctx).warnings.join()).toContain("overlap");
  expect(checkFolder([...made.files, { path: "definition/report.json", text: "{" }], ["definition/report.json"], ctx).errors.join()).toContain("not valid JSON");
});

test("the AI's tools on a server folder: outline, add visuals, patch, refused writes, undo, read", async () => {
  run("INSERT INTO user (id, account, name) VALUES (1, 'u', 'U') ON CONFLICT DO NOTHING");
  const datasetId = row<{ id: number }>("INSERT INTO dataset (name, pbi_id, owner_id) VALUES ('Sales', ?, 1) RETURNING id", DATASET)!.id;
  const table = row<{ id: number }>("INSERT INTO model_table (dataset_id, name) VALUES (?, 'Sales') RETURNING id", datasetId)!.id;
  run("INSERT INTO model_column (dataset_id, table_id, table_name, name, data_type) VALUES (?, ?, 'Sales', 'Country', 'string'), (?, ?, 'Sales', 'Amount', 'double')", datasetId, table, datasetId, table);
  run("INSERT INTO measure (dataset_id, table_id, table_name, name) VALUES (?, ?, 'Sales', 'Total Sales')", datasetId, table);
  run("INSERT INTO visual_role (visual_type, role, position) VALUES ('clusteredColumnChart', 'Category', 0), ('clusteredColumnChart', 'Y', 1) ON CONFLICT DO NOTHING");
  await asUser(1, async () => {
    const id = await createServerReport("Sales", { datasetId });
    const r = folderReport(id)!;
    expect(r.folder_place).toBe("server");
    expect(existsSync(join(r.folder!, "..", "Sales.pbip"))).toBe(true);
    const effects: string[] = [];
    const ctx: any = { userId: 1, scope: {}, item: { kind: "report", id }, writable: [{ kind: "report", id }], conversation: { id: "c", screen: "builder", asked: true, scratch: {} }, browser: async () => Promise.reject(new Error("no browser")), effect: (n: string) => effects.push(n), status: () => undefined, signal: new AbortController().signal };

    expect(await tools.reportOutline.run({}, ctx)).toContain('Page "Page 1"');
    const added = String(await tools.addReportVisuals.run({ page: "Page 1", visuals: [{ type: "clusteredColumnChart", x: 20, y: 20, width: 600, height: 400, fields: { Category: ["'Sales'[Country]"], Y: ["[Total Sales]"] }, title: "Sales by country" }] }, ctx));
    expect(added).toContain('clusteredColumnChart "Sales by country"');
    expect(effects).toContain("files");
    const files = await folderFiles(r);
    const path = files.find((f) => f.path.endsWith("/visual.json"))!.path;
    expect(await tools.reportOutline.run({}, ctx)).toContain("Category='Sales'[Country] | Y='Sales'[Total Sales]");

    // A wrong field is refused whole: nothing written.
    await expect(tools.writeReportFiles.run({ files: [{ path, patch: [{ op: "set", pointer: "/visual/query/queryState/Category/projections/0/field/Column/Property", value: "Nope" }] }] }, ctx)).rejects.toThrow("Nothing was written");
    await tools.writeReportFiles.run({ files: [{ path, patch: [{ op: "set", pointer: "/position/x", value: 40 }] }] }, ctx);
    expect(JSON.parse(await readFile(join(r.folder!, ...path.split("/")), "utf8")).position.x).toBe(40);
    await tools.undoReportFiles.run({ steps: 1 }, ctx);
    expect(JSON.parse(await readFile(join(r.folder!, ...path.split("/")), "utf8")).position.x).toBe(20);
    // The visual removed (its folder), then the removal undone.
    await tools.writeReportFiles.run({ files: [{ path: path.replace("visual.json", ""), delete: true }] }, ctx);
    expect(existsSync(join(r.folder!, ...path.split("/")))).toBe(false);
    await tools.undoReportFiles.run({}, ctx);
    expect(existsSync(join(r.folder!, ...path.split("/")))).toBe(true);
    const read = String(await tools.readReportFiles.run({ paths: [path, "definition/pages/"], pointer: "/position" }, ctx));
    expect(read).toContain('"x":20');
    expect(read).toContain("definition/pages/pages.json");
    // Patterns: every visual's place in one call, one line each; the same patch to every matching file.
    const many = String(await tools.readReportFiles.run({ paths: ["definition/pages/*/visuals/*/visual.json", "definition/nothing/*.json"], pointer: "/position" }, ctx));
    expect(many).toContain(`${path}: {`);
    expect(many).toContain("Nothing at: definition/nothing/*.json");
    await tools.writeReportFiles.run({ files: [{ path: "definition/pages/**/visual.json", patch: [{ op: "set", pointer: "/position/y", value: 30 }] }] }, ctx);
    expect(JSON.parse(await readFile(join(r.folder!, ...path.split("/")), "utf8")).position.y).toBe(30);
    // Another user's conversation cannot change it.
    await expect(tools.writeReportFiles.run({ files: [{ path, patch: [] }] }, { ...ctx, writable: [] })).rejects.toThrow("cannot be changed");
  });
});

test("a folder as a .pbix: its files under Report/, live-connected, its own theme kept", async () => {
  const made = await newReportFiles("R", { pbi_id: DATASET, name: "Sales", workspace_id: null });
  const { partsOf } = await import("../../server/folders/store");
  const data = await folderPbix(partsOf(made.files), DATASET);
  const zip = await JSZip.loadAsync(data);
  expect(zip.file("Report/definition/report.json")).toBeTruthy();
  expect(zip.file("Report/definition.pbir")).toBeNull();
  expect(JSON.parse(await zip.file("Connections")!.async("string")).Connections[0].PbiModelDatabaseName).toBe(DATASET);
  expect((await pbixParts(data)).filter((p) => p.path.startsWith("definition/")).length).toBe(made.files.filter((f) => f.path.startsWith("definition/")).length);
});

/* ---------------------------- The browser's folder functions on a fake folder ---------------------------- */

type Node = { kind: "file"; data: Uint8Array<ArrayBufferLike>; modified: number } | { kind: "directory"; children: Map<string, Node> };
function fakeDir(name: string, node: Extract<Node, { kind: "directory" }> = { kind: "directory", children: new Map() }): any {
  return {
    kind: "directory",
    name,
    async *entries() {
      for (const [n, c] of node.children) yield [n, c.kind === "directory" ? fakeDir(n, c) : fakeFile(n, c)];
    },
    async getDirectoryHandle(n: string, o?: { create?: boolean }) {
      let c = node.children.get(n);
      if (!c && o?.create) node.children.set(n, (c = { kind: "directory", children: new Map() }));
      if (!c || c.kind !== "directory") throw Object.assign(new Error("NotFound"), { name: "NotFoundError" });
      return fakeDir(n, c);
    },
    async getFileHandle(n: string, o?: { create?: boolean }) {
      let c = node.children.get(n);
      if (!c && o?.create) node.children.set(n, (c = { kind: "file", data: new Uint8Array(), modified: Date.now() }));
      if (!c || c.kind !== "file") throw Object.assign(new Error("NotFound"), { name: "NotFoundError" });
      return fakeFile(n, c);
    },
    async removeEntry(n: string) {
      if (!node.children.delete(n)) throw new Error("NotFound");
    },
    async queryPermission() {
      return "granted";
    },
  };
}
function fakeFile(name: string, node: Extract<Node, { kind: "file" }>): any {
  return {
    kind: "file",
    name,
    async getFile() {
      return new File([node.data as BlobPart], name, { lastModified: node.modified });
    },
    async createWritable() {
      let data: Uint8Array = new Uint8Array();
      return {
        async write(x: string | Uint8Array) {
          data = typeof x === "string" ? new TextEncoder().encode(x) : x;
        },
        async close() {
          node.data = data;
          node.modified = Date.now();
        },
      };
    },
  };
}

test("the browser's folder: list, read (text and pictures), write, remove with the folders left empty", async () => {
  const { listFiles, readFiles, writeFiles, removeFiles } = await import("../../src/features/folder");
  const root = fakeDir("Sales.Report");
  await writeFiles(root, [{ path: "definition/pages/p1/visuals/v1/visual.json", text: '{"name":"v1"}' }, { path: "StaticResources/a.png", base64: "AAEC" }, { path: ".pbi/cache.abf", text: "x" }]);
  const listed = (await listFiles(root)).map((f) => f.path).sort();
  expect(listed).toEqual(["StaticResources/a.png", "definition/pages/p1/visuals/v1/visual.json"]);
  const [json, png] = await readFiles(root, ["definition/pages/p1/visuals/v1/visual.json", "StaticResources/a.png"]);
  expect(json.text).toBe('{"name":"v1"}');
  expect(png.base64).toBe("AAEC");
  await removeFiles(root, ["definition/pages/p1/visuals/v1/visual.json"]);
  expect((await listFiles(root)).map((f) => f.path)).toEqual(["StaticResources/a.png"]);
  // The visual's, the page's… folders went with it (they were left empty); the folder itself stays.
  const left: string[] = [];
  for await (const [n] of root.entries()) left.push(n);
  expect(left.sort()).toEqual([".pbi", "StaticResources"]);
});
