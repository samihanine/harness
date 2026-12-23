/**
 * A report made from scratch is live-connected to its model; Power BI Desktop refuses it ("Invalid connection properties")
 * without the service's id for that model: it is taken from the service's own export of the imported copy, else from its
 * viewer; without it, the connection takes the form that needs none.
 */
import { expect, mock, test } from "bun:test";
import JSZip from "jszip";

let exported: Uint8Array | Error = new Error("not exported");
let failures = 0;
let models: { id: number; dbName: string }[] | undefined;
let cluster = "https://wabi-test-redirect.analysis.windows.net";
const asked: string[] = [];
const real = await import("../../server/ms/api");
mock.module("../../server/ms/api", () => ({
  ...real,
  pbi: async () => ({ embedUrl: `https://app.powerbi.com/reportEmbed?config=${btoa(JSON.stringify({ clusterUrl: cluster }))}` }),
  request: async (_service: string, path: string) => {
    if (path.startsWith("https:")) return (asked.push(path), models ? Response.json({ models }) : new Response("no", { status: 403 }));
    if (failures > 0 && failures--) throw new Error("Power BI refused to export the report (404)");
    if (exported instanceof Error) throw exported;
    return new Response(exported as unknown as BodyInit);
  },
}));
const { blankPbix, opensInDesktop, withServiceModelId: withId } = await import("../../server/pbi/pbix");
/** No waits between tries here. */
const withServiceModelId = (data: Uint8Array, copy: { id: string }, waits = [0], model?: { name: string; workspace?: string }) => withId(data, copy, model, waits);

const exportWith = async (connections: object) => {
  const zip = new JSZip();
  zip.file("Connections", JSON.stringify(connections));
  return zip.generateAsync({ type: "uint8array" });
};
const connectionsOf = async (data: Uint8Array) => JSON.parse(await (await JSZip.loadAsync(data)).file("Connections")!.async("string"));
const DATASET = "d3e1343d-5fd1-4fb2-97f7-574488187ef6";

test("the service's model id is put in the connection of a blank report, the rest is kept", async () => {
  exported = await exportWith({ Version: 2, Connections: [{ ConnectionType: "pbiServiceLive", PbiServiceModelId: 1692486 }], RemoteArtifacts: [{ DatasetId: DATASET, ReportId: "copy" }] });
  const blank = await blankPbix(DATASET);
  expect((await connectionsOf(blank)).Connections[0].PbiServiceModelId).toBeUndefined();
  const fixed = await connectionsOf(await withServiceModelId(blank, { id: "copy" }));
  expect(fixed.Connections[0].PbiServiceModelId).toBe(1692486);
  expect(fixed.Connections[0].PbiModelDatabaseName).toBe(DATASET);
  expect(fixed.Connections[0].ConnectionString).toContain(`Initial Catalog=${DATASET}`);
  // Only the model id is taken from the export: the copy's own report is not put in the file.
  expect(fixed.RemoteArtifacts).toBeUndefined();
});

test("a file that has the id is returned as it is", async () => {
  const blank = await blankPbix("11111111-1111-1111-1111-111111111111");
  exported = await exportWith({ Connections: [{ ConnectionType: "pbiServiceLive", PbiServiceModelId: 7 }] });
  const withId = await withServiceModelId(blank, { id: "copy" });
  expect(await withServiceModelId(withId, { id: "copy" })).toBe(withId);
});

test("no export: the id of the report's own viewer, asked to Power BI only", async () => {
  const id = "33333333-3333-3333-3333-333333333333";
  exported = new Error("Power BI refused to export the report (404)");
  models = [{ id: 1, dbName: "another" }, { id: 99, dbName: id.toUpperCase() }];
  cluster = "https://elsewhere.example.com";
  await expect(withServiceModelId(await blankPbix(id), { id: "copy" })).rejects.toThrow("model's id");
  expect(asked).toEqual([]);
  cluster = "https://wabi-test-redirect.analysis.windows.net";
  const fixed = await withServiceModelId(await blankPbix(id), { id: "copy" });
  expect((await connectionsOf(fixed)).Connections[0].PbiServiceModelId).toBe(99);
  models = undefined;
});

test("no id at all: the form of connection that needs none, never a file Desktop refuses", async () => {
  const id = "44444444-4444-4444-4444-444444444444";
  exported = await exportWith({ Connections: [] });
  const fixed = await withServiceModelId(await blankPbix(id), { id: "copy" }, [0], { name: "Stock", workspace: "Retail" });
  const c = (await connectionsOf(fixed)).Connections[0];
  expect(c).toMatchObject({ ConnectionType: "pbiServiceXmlaStyleLive", PbiServiceModelId: null, PbiModelVirtualServerName: "sobe_wowvirtualserver", PbiModelDatabaseName: id });
  expect(c.ConnectionString).toBe('Data Source="powerbi://api.powerbi.com/v1.0/myorg/Retail";Initial Catalog="Stock";Integrated Security=ClaimsToken');
  await expect(withServiceModelId(await blankPbix(id), { id: "copy" })).rejects.toThrow("model's id");
});

test("an export refused just after the import is asked again; Desktop's check of the connection", async () => {
  const blank = await blankPbix("22222222-2222-2222-2222-222222222222");
  expect(await opensInDesktop(blank)).toBe(false);
  exported = await exportWith({ Connections: [{ ConnectionType: "pbiServiceLive", PbiServiceModelId: 42 }] });
  failures = 2;
  const fixed = await withServiceModelId(blank, { id: "copy" }, [0, 1, 1]);
  expect((await connectionsOf(fixed)).Connections[0].PbiServiceModelId).toBe(42);
  expect(await opensInDesktop(fixed)).toBe(true);
});

test("a model's id once known is not asked again", async () => {
  exported = new Error("Power BI refused to export the report (404)");
  // DATASET's id (1692486) was given by the first test's export.
  const fixed = await withServiceModelId(await blankPbix(DATASET), { id: "another copy" });
  expect((await connectionsOf(fixed)).Connections[0].PbiServiceModelId).toBe(1692486);
});
