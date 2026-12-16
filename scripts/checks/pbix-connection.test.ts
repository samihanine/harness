/**
 * A report made from scratch is live-connected to its model; Power BI Desktop refuses it ("Invalid connection properties")
 * without the service's id for that model: it is taken from the service's own export of the imported copy.
 */
import { expect, mock, test } from "bun:test";
import JSZip from "jszip";

let exported: Uint8Array | Error = new Error("not exported");
let failures = 0;
const real = await import("../../server/ms/api");
mock.module("../../server/ms/api", () => ({
  ...real,
  request: async () => {
    if (failures > 0 && failures--) throw new Error("Power BI refused to export the report (404)");
    if (exported instanceof Error) throw exported;
    return new Response(exported as unknown as BodyInit);
  },
}));
const { blankPbix, opensInDesktop, withServiceModelId: withId } = await import("../../server/pbi/pbix");
/** No waits between tries here. */
const withServiceModelId = (data: Uint8Array, copy: { id: string }, waits = [0]) => withId(data, copy, waits);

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

test("a file that has the id, or whose id the service cannot give, is returned as it is", async () => {
  const blank = await blankPbix(DATASET);
  exported = await exportWith({ Connections: [{ ConnectionType: "pbiServiceLive", PbiServiceModelId: 7 }] });
  const withId = await withServiceModelId(blank, { id: "copy" });
  exported = new Error("Power BI refused to export the report (404)");
  expect(await withServiceModelId(blank, { id: "copy" })).toBe(blank);
  expect(await withServiceModelId(withId, { id: "copy" })).toBe(withId);
  exported = await exportWith({ Connections: [] });
  expect(await withServiceModelId(blank, { id: "copy" })).toBe(blank);
});

test("an export refused just after the import is asked again; Desktop's check of the connection", async () => {
  const blank = await blankPbix(DATASET);
  expect(await opensInDesktop(blank)).toBe(false);
  exported = await exportWith({ Connections: [{ ConnectionType: "pbiServiceLive", PbiServiceModelId: 42 }] });
  failures = 2;
  const fixed = await withServiceModelId(blank, { id: "copy" }, [0, 1, 1]);
  expect((await connectionsOf(fixed)).Connections[0].PbiServiceModelId).toBe(42);
  expect(await opensInDesktop(fixed)).toBe(true);
});
