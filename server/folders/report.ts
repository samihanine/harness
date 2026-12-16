/**
 * A Builder report's folder and Power BI: the folder (PBIR files) is the report; its preview is a private copy in the
 * user's My workspace, imported from the folder's files when they changed (a .pbix made of the files and a live
 * connection to the model: their own theme kept), one import at a time per report. The .pbix downloaded or sent in
 * Teams is made the same way, with the service's model id Power BI Desktop needs. A save in Power BI's editor (Edit)
 * is written back into the folder. New folders (a new report, a Teams assistant's) start from a blank page.
 */
import { createHash } from "node:crypto";
import { existsSync, readFileSync } from "node:fs";
import { mkdir, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { asUser, currentUserId, row, rows, run } from "../db";
import { pbi } from "../ms/api";
import { forgetReport } from "../capture/browser";
import { anyReportDefinition, decode, partText, type Part } from "../pbi/definitions";
import { blankPbix, folderPbix, importPbix, pbixParts, withServiceModelId } from "../pbi/pbix";
import { isLegacy, legacyToPbir } from "../pbi/legacy";
import { addDataset, datasetByPbi, datasetRow, type DatasetRow } from "../library/datasets";
import { reportRow, type ReportRow } from "../library/reports";
import { DATA_DIR } from "../settings";
import { browserStore, isText, partsOf, remember, SERVER_FOLDERS, serverStore, snapshot, type FileContent, type FolderStore } from "./store";

export type FolderReport = ReportRow & { folder: string | null; folder_place: "browser" | "server" | null };
type Browser = (action: string, args?: Record<string, unknown>) => Promise<unknown>;

/** The name of a Builder report's private copy in My workspace (one per report row). */
export const importName = (name: string, reportId: number) => `[Assistant] ${name.replace(/\.pbix$/i, "").slice(0, 80)} · ${reportId}`;

export const folderReport = (id: number) => reportRow(id) as FolderReport | undefined;

/** A report's folder: on the server, or the user's through the Builder screen (`browser`: the screen's actions). */
export function storeOf(r: FolderReport, browser?: Browser): FolderStore {
  if (r.folder_place === "server" && r.folder) return serverStore(r.folder);
  if (r.folder_place !== "browser") throw new Error(`Report ${r.id} "${r.name}" has no folder.`);
  if (!browser) throw new Error(`Report ${r.id} "${r.name}" is a folder on the user's computer: it is changed from the Builder screen only.`);
  return browserStore(browser, r.id);
}

/** Every file of the report's folder (only those changed since the last look are read). */
export const folderFiles = (r: FolderReport, browser?: Browser) => snapshot(r.id, storeOf(r, browser));

/* ---------------------------------------- The model ---------------------------------------- */

/** The model definition.pbir points to: a model of the service (its dataset id), or a local .SemanticModel folder. */
export function modelOfPbir(text: string | undefined): { pbiId?: string; path?: string } {
  if (!text) return {};
  let j: any;
  try {
    j = JSON.parse(text.replace(/^﻿/, ""));
  } catch {
    return {};
  }
  const ref = j?.datasetReference ?? {};
  if (ref.byPath?.path) return { path: String(ref.byPath.path) };
  const c = ref.byConnection ?? {};
  const guid = "([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})";
  const s = String(c.connectionString ?? "");
  const id = s.match(new RegExp(`semanticmodelid=${guid}`, "i"))?.[1] ?? c.pbiModelDatabaseName ?? s.match(new RegExp(`initial catalog=\\"?${guid}`, "i"))?.[1];
  return id ? { pbiId: String(id).toLowerCase() } : {};
}

/** definition.pbir live-connected to a model of the service (the form Power BI Desktop writes). */
export async function pbirOf(d: Pick<DatasetRow, "pbi_id" | "name" | "workspace_id">) {
  const workspace = d.workspace_id ? ((await pbi(`/groups?$filter=id eq '${d.workspace_id}'`).catch(() => undefined))?.value?.[0]?.name as string | undefined) : undefined;
  const source = `powerbi://api.powerbi.com/v1.0/myorg/${workspace ?? (d.workspace_id ? d.workspace_id : "me")}`;
  return JSON.stringify(
    {
      $schema: "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
      version: "4.0",
      datasetReference: { byConnection: { connectionString: `Data Source="${source}";initial catalog="${d.name.replace(/"/g, "")}";integrated security=ClaimsToken;semanticmodelid=${d.pbi_id}` } },
    },
    null,
    2,
  );
}

/**
 * The model of the report: the one definition.pbir points to (added to the library when it is not there), else the
 * one chosen for the report (a folder whose model is local: the preview needs one of the service).
 */
export async function reportDataset(r: FolderReport, files: FileContent[]): Promise<DatasetRow> {
  const { pbiId, path } = modelOfPbir(files.find((f) => f.path === "definition.pbir")?.text);
  if (pbiId) {
    let d = datasetByPbi(pbiId);
    if (!d) d = datasetRow(await addDataset("", { ref: { id: pbiId }, public: false }));
    if (!d) throw new Error("The report's model could not be read in Power BI: you need the Build permission on it.");
    if (r.dataset_id !== d.id) run("UPDATE report SET dataset_id = ? WHERE id = ?", d.id, r.id);
    return d;
  }
  const chosen = r.dataset_id ? datasetRow(r.dataset_id) : undefined;
  if (chosen) return chosen;
  throw new Error(`The report's model is ${path ? `a local folder (${path})` : "not a semantic model of the service (definition.pbir names none)"}: choose the published semantic model it stands for to see the report.`);
}

/* ---------------------------------------- Preview ---------------------------------------- */

const imported = new Map<number, string>();
const running = new Map<number, Promise<unknown>>();

const hashOf = (parts: Part[]) => createHash("sha256").update(parts.map((p) => `${p.path}\n${p.payload}`).sort().join("\n")).digest("hex");

/** One job at a time per report (an import replaces the copy: two at once would race). */
function serial<T>(reportId: number, job: () => Promise<T>): Promise<T> {
  const next = (running.get(reportId) ?? Promise.resolve()).catch(() => undefined).then(job);
  running.set(reportId, next);
  void next.finally(() => running.get(reportId) === next && running.delete(reportId)).catch(() => undefined);
  return next;
}

/** Whether an import of the report is under way (the screen shows it). */
export const previewing = (reportId: number) => running.has(reportId);

/**
 * The report's copy in Power BI made from the folder's files (imported only when they changed since the last import).
 * Returns whether it was imported again.
 */
export function previewReport(reportId: number, files: FileContent[], status?: (label: string) => void) {
  const job = serial(reportId, async () => {
    const r = folderReport(reportId);
    if (!r) throw new Error(`No report ${reportId}.`);
    const parts = partsOf(files);
    if (!parts.some((p) => p.path === "definition/report.json" || p.path === "report.json")) throw new Error("The folder holds no report definition (definition/report.json): is it a .Report folder of a Power BI project?");
    const hash = hashOf(parts);
    if (r.pbi_id && imported.get(reportId) === hash) return { imported: false };
    const d = await reportDataset(r, files);
    status?.("Showing the folder's report in Power BI…");
    const copy = await importPbix(await folderPbix(parts, d.pbi_id), importName(r.name, r.id), { theme: false });
    run("UPDATE report SET pbi_id = ?, workspace_id = NULL, pbi_dataset_id = ?, pbi_dataset_workspace_id = ?, refreshed_at = CURRENT_TIMESTAMP WHERE id = ?", copy.id, copy.datasetId ?? d.pbi_id, copy.datasetGroupId ?? null, reportId);
    imported.set(reportId, hash);
    await forgetReport(copy.id);
    return { imported: true };
  });
  job.then(() => previewErrors.delete(reportId), (e) => previewErrors.set(reportId, e instanceof Error ? e.message : String(e)));
  return job;
}

/** The last preview's failure per report (said to the AI and shown on the screen). */
export const previewErrors = new Map<number, string>();

/** The folder's report as a .pbix live-connected to its model (Power BI Desktop opens it). */
export async function folderReportPbix(reportId: number, files: FileContent[]): Promise<Uint8Array> {
  await previewReport(reportId, files);
  const r = folderReport(reportId)!;
  const d = await reportDataset(r, files);
  return withServiceModelId(await folderPbix(partsOf(files), d.pbi_id), { id: r.pbi_id! });
}

/**
 * What a save in Power BI's editor changed: the copy's definition as the folder's files (those that differ), and the
 * definition files it no longer has. Kept as imported (no new import for it).
 */
export async function pulledFiles(reportId: number, current: FileContent[]): Promise<{ files: FileContent[]; removed: string[] }> {
  const r = folderReport(reportId);
  if (!r?.pbi_id) throw new Error("The report is not shown in Power BI yet.");
  const parts = await anyReportDefinition({ id: r.pbi_id });
  const now = new Map(current.map((f) => [f.path, f]));
  const files = parts
    .map((p) => (isText(p.path) ? { path: p.path, text: partText(p) } : { path: p.path, base64: p.payload }))
    .filter((f) => {
      const was = now.get(f.path);
      return !was || (f.text !== undefined ? normalized(was.text) !== normalized(f.text) : was.base64 !== f.base64);
    });
  const kept = new Set(parts.map((p) => p.path));
  const removed = current.filter((f) => (f.path.startsWith("definition/") || f.path === "report.json") && !kept.has(f.path)).map((f) => f.path);
  const after = [...current.filter((f) => !removed.includes(f.path) && !files.some((x) => x.path === f.path)), ...files];
  imported.set(reportId, hashOf(partsOf(after)));
  return { files, removed };
}

/** Two JSON texts compared by their content, not their spacing. */
function normalized(text: string | undefined) {
  if (text === undefined) return undefined;
  try {
    return JSON.stringify(JSON.parse(text.replace(/^﻿/, "")));
  } catch {
    return text;
  }
}

/* --------------------------------------- New folders --------------------------------------- */

const safeName = (s: string) => s.replace(/[\\/:*?"<>|]/g, "_").replace(/\s+/g, " ").trim().slice(0, 80) || "Report";

/**
 * A new report's files: `<Name>.pbip` next to the folder, and in `<Name>.Report`: definition.pbir (live-connected to
 * the model), .platform, a blank page (the app's theme). Paths relative to the .Report folder; the .pbip apart.
 */
export async function newReportFiles(name: string, d: Pick<DatasetRow, "pbi_id" | "name" | "workspace_id">) {
  const folder = `${safeName(name)}.Report`;
  const parts = await pbixParts(await blankPbix(d.pbi_id));
  const files: FileContent[] = [
    { path: "definition.pbir", text: await pbirOf(d) },
    { path: ".platform", text: JSON.stringify({ $schema: "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json", metadata: { type: "Report", displayName: safeName(name) }, config: { version: "2.0", logicalId: crypto.randomUUID() } }, null, 2) },
    ...parts.map((p) => (isText(p.path) ? { path: p.path, text: pretty(decode(p.payload)) } : { path: p.path, base64: p.payload })),
  ];
  const pbip = { path: `${safeName(name)}.pbip`, text: JSON.stringify({ $schema: "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json", version: "1.0", artifacts: [{ report: { path: folder } }], settings: { enableAutoRecovery: true } }, null, 2) };
  return { folder, files, pbip };
}

const pretty = (text: string) => {
  try {
    return JSON.stringify(JSON.parse(text.replace(/^﻿/, "")), null, 2);
  } catch {
    return text;
  }
};

/** A report row for a folder (its preview is made at the first look). */
export function insertFolderReport(name: string, o: { folder: string; place: "browser" | "server"; datasetId?: number | null; description?: string }) {
  return row<{ id: number }>(
    "INSERT INTO report (name, description, kind, detail, format, live, owner_id, public, folder, folder_place, dataset_id) VALUES (?, ?, 'pbix', 'definition', 'PBIR', 1, ?, 0, ?, ?, ?) RETURNING id",
    name, o.description ?? null, currentUserId(), o.folder, o.place, o.datasetId ?? null,
  )!.id;
}

/** A report made on the server (a Teams assistant's): a folder of its own under .local/folders/<id>/. */
export async function createServerReport(name: string, o: { datasetId?: number; files?: FileContent[]; description?: string }) {
  const d = o.datasetId ? datasetRow(o.datasetId) : undefined;
  if (o.datasetId && (!d || !(d.public || d.owner_id === currentUserId()))) throw new Error(`No semantic model ${o.datasetId}.`);
  const made = o.files ? { folder: `${safeName(name)}.Report`, files: o.files, pbip: undefined } : await newReportFiles(name, d!);
  const id = insertFolderReport(name, { folder: "", place: "server", datasetId: d?.id ?? null, description: o.description });
  const root = join(SERVER_FOLDERS, String(id));
  const dir = join(root, made.folder);
  await serverStore(dir).write(made.files);
  if (made.pbip) await writeFile(join(root, made.pbip.path), made.pbip.text!);
  run("UPDATE report SET folder = ? WHERE id = ?", dir, id);
  return id;
}

/** A .pbix (sent in a chat) as a report on the server: its definition as PBIR files (the old format converted). */
export async function serverReportFromPbix(data: Uint8Array, name: string, status?: (label: string) => void) {
  const files = await pbixFolderFiles(data);
  const pbiId = modelOfPbir(files.find((f) => f.path === "definition.pbir")?.text).pbiId;
  const d = pbiId ? (datasetByPbi(pbiId) ?? datasetRow(await addDataset("", { ref: { id: pbiId }, public: false }).catch(() => 0))) : undefined;
  const id = await createServerReport(name, { files, datasetId: d?.id });
  const r = folderReport(id)!;
  await previewReport(id, await folderFiles(r), status).catch(() => undefined);
  return id;
}

/** A .pbix's report as the files of a .Report folder (PBIR; the old format converted), with its connection as definition.pbir. */
export async function pbixFolderFiles(data: Uint8Array): Promise<FileContent[]> {
  let parts = await pbixParts(data);
  if (isLegacy(parts)) parts = legacyToPbir(parts).parts;
  const JSZip = (await import("jszip")).default;
  const zip = await JSZip.loadAsync(data);
  const raw = await zip.file("Connections")?.async("string");
  const live = raw ? JSON.parse(raw.replace(/^﻿/, "")).Connections?.find((c: any) => c.ConnectionType === "pbiServiceLive") : undefined;
  const pbiId = live?.PbiModelDatabaseName as string | undefined;
  const d = pbiId ? (datasetByPbi(pbiId) ?? { pbi_id: pbiId, name: "Model", workspace_id: null }) : undefined;
  return [
    ...(d ? [{ path: "definition.pbir", text: await pbirOf(d) }] : []),
    ...parts.map((p) => (isText(p.path) ? { path: p.path, text: pretty(decode(p.payload)) } : { path: p.path, base64: p.payload })),
  ];
}

/** The old Builder reports (a .pbix kept on the server, their definition as rows) made folders on the server, once. */
export async function convertOldReports() {
  const old = rows<{ id: number; name: string; owner_id: number | null }>("SELECT id, name, owner_id FROM report WHERE kind = 'pbix' AND folder IS NULL");
  for (const r of old) {
    const file = join(DATA_DIR, "pbix", `${r.id}.pbix`);
    if (!existsSync(file)) continue;
    if (!r.owner_id) continue;
    try {
      const files = await asUser(r.owner_id, () => pbixFolderFiles(new Uint8Array(readFileSync(file))));
      const dir = join(SERVER_FOLDERS, String(r.id), `${safeName(r.name)}.Report`);
      await mkdir(dir, { recursive: true });
      await serverStore(dir).write(files);
      run("UPDATE report SET folder = ?, folder_place = 'server', format = 'PBIR' WHERE id = ?", dir, r.id);
      for (const t of ["page", "bookmark", "report_measure", "filter", "report_part"]) run(`DELETE FROM ${t} WHERE report_id = ?`, r.id);
    } catch (e) {
      console.warn(`Builder report ${r.id} could not be made a folder: ${e instanceof Error ? e.message : e}`);
    }
  }
}

/** Files the server wrote in the folder (kept in the snapshot: not read again). */
export async function writeFolder(r: FolderReport, store: FolderStore, files: FileContent[], removed: string[] = []) {
  if (files.length) await store.write(files);
  if (removed.length) await store.remove(removed);
  remember(r.id, files, removed);
}
