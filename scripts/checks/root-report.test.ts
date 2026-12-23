/** A report's folder opened as the project itself: its report is found, listed and read as in any other project. */
import { expect, test } from "bun:test";
import { mkdir, mkdtemp, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { reportFolderOf } from "@shared/files";
import { inProject, relativePath, resolvePath, tree } from "../../server/projects";
import { folderStore } from "../../server/folders/store";

const make = async (name: string) => {
  const path = join(await mkdtemp("/tmp/root-"), name);
  await mkdir(join(path, "definition/pages"), { recursive: true });
  for (const f of ["definition.pbir", "definition/report.json", "notes.xlsx"]) await writeFile(join(path, f), "{}");
  return { path };
};

test("Every way of naming the report gives its folder", async () => {
  const p = await make("Sales.Report");
  for (const given of ["Sales.Report", ".", p.path, "sales.report"]) expect([given, inProject(p, given)]).toEqual([given, "Sales.Report"]);
  expect(resolvePath(p, "Sales.Report")).toBe(p.path);
  for (const given of ["definition/report.json", "Sales.Report/definition/report.json", join(p.path, "definition/report.json")]) expect(inProject(p, given)).toBe("Sales.Report/definition/report.json");
  expect(resolvePath(p, "Sales.Report/definition/report.json")).toBe(join(p.path, "definition/report.json"));
  expect(relativePath(p, join(p.path, "definition.pbir"))).toBe("Sales.Report/definition.pbir");
  expect(inProject(p, "")).toBe("");
  expect(() => resolvePath(p, "Sales.Report/../../x")).toThrow();
});

test("The tree has the report and the other files; the report holds only its own", async () => {
  const p = await make("Sales");
  const { entries } = await tree(p);
  expect(entries.filter((e) => !reportFolderOf(e.path)?.inside).map((e) => e.path).sort()).toEqual(["notes.xlsx", "Sales.Report"].sort());
  expect(entries.find((e) => e.path === "Sales.Report/definition/report.json")?.size).toBe(2);
  expect((await folderStore(p.path).list()).map((f) => f.path).sort()).toEqual(["definition.pbir", "definition/report.json"]);
});

test("An ordinary project is as before", async () => {
  const p = { path: await mkdtemp("/tmp/plain-") };
  await mkdir(join(p.path, "A.Report/definition"), { recursive: true });
  expect(inProject(p, "A.Report/definition")).toBe("A.Report/definition");
  expect(inProject(p, ".")).toBe(".");
});
