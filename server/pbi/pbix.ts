/**
 * The Builder works on a .pbix the user drops (a report live-connected to a semantic model, or with its own
 * model): it is imported privately into the user's "My workspace" (Imports API, works on Pro) so the app shows it
 * embedded, as Power BI draws it; the Builder's tools then change that copy's definition (PBIR, or the old
 * format shown as PBIR), and the .pbix to download is the dropped file with the copy's current definition put
 * back in — its connection to the model untouched. The model itself is never changed: a Build right on it is
 * enough (report measures live in the report).
 */
import JSZip from "jszip";
import type { Ref } from "@shared/types";
import theme from "../../assets/theme/dior-theme.json";
import baseTheme from "../../assets/theme/CY24SU10.json";
import { pbi, request, scope } from "../ms/api";
import { anyReportDefinition, partText, textPart, type Part } from "./definitions";

export type PbixInfo = { format: "PBIR" | "PBIR-Legacy"; datasetId?: string; live: boolean; pages: number };

/** The theme of every report the app makes or sends: its resource name inside the .pbix. */
const THEME_FILE = "Dior_Distribution_Dashboard.json";
type Json = Record<string, any>;

/**
 * Puts the app's theme (assets/theme) on a .pbix as its custom theme, whatever its format: the theme file in the report's
 * registered resources, the report's theme collection pointing at it (the report's previous custom theme is dropped).
 */
async function applyTheme(zip: JSZip) {
  const resources = "Report/StaticResources/RegisteredResources";
  const layout = zip.file("Report/Layout");
  const pbir = zip.file("Report/definition/report.json");
  if (!layout && !pbir) return;
  const drop = (path: string) => path !== THEME_FILE && zip.remove(`${resources}/${path}`);
  if (pbir) {
    const report: Json = JSON.parse((await pbir.async("string")).replace(/^﻿/, ""));
    report.themeCollection = { ...report.themeCollection, customTheme: { name: THEME_FILE, reportVersionAtImport: { visual: "2.1.0", report: "2.1.0", page: "2.0.0" }, type: "RegisteredResources" } };
    const packages: Json[] = (report.resourcePackages ??= []);
    let registered = packages.find((p) => p.type === "RegisteredResources");
    if (!registered) packages.push((registered = { name: "RegisteredResources", type: "RegisteredResources", items: [] }));
    for (const old of registered.items.filter((i: Json) => i.type === "CustomTheme")) drop(old.path);
    registered.items = [...registered.items.filter((i: Json) => i.type !== "CustomTheme"), { name: THEME_FILE, path: THEME_FILE, type: "CustomTheme" }];
    zip.file("Report/definition/report.json", JSON.stringify(report));
  } else if (layout) {
    const report: Json = JSON.parse(utf16(await layout.async("uint8array")));
    const config: Json = JSON.parse(report.config ?? "{}");
    config.themeCollection = { ...config.themeCollection, customTheme: { name: THEME_FILE, version: config.themeCollection?.baseTheme?.version ?? "5.59", type: 2 } };
    const packages: Json[] = (report.resourcePackages ??= []);
    let registered = packages.find((p) => p.resourcePackage?.name === "RegisteredResources")?.resourcePackage;
    if (!registered) packages.push({ resourcePackage: (registered = { name: "RegisteredResources", type: 1, items: [], disabled: false }) });
    for (const old of registered.items.filter((i: Json) => i.type === 201)) drop(old.path);
    registered.items = [...registered.items.filter((i: Json) => i.type !== 201), { type: 201, path: THEME_FILE, name: THEME_FILE }];
    report.config = JSON.stringify(config);
    zip.file("Report/Layout", toUtf16(JSON.stringify(report)));
  }
  zip.file(`${resources}/${THEME_FILE}`, JSON.stringify(theme));
  const types = zip.file("[Content_Types].xml");
  if (types) {
    const xml = await types.async("string");
    if (!/Extension="json"/i.test(xml)) zip.file("[Content_Types].xml", xml.replace(/(<Types[^>]*>)/, '$1<Default Extension="json" ContentType="" />'));
  }
}

/** The .pbix with the app's theme on it. */
export async function themedPbix(data: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  await applyTheme(zip);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Legacy pbix files keep their Layout in UTF-16 LE. */
const utf16 = (bytes: Uint8Array) => new TextDecoder("utf-16le").decode(bytes).replace(/^﻿/, "");
const toUtf16 = (text: string) => {
  const out = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    out[i * 2] = c & 0xff;
    out[i * 2 + 1] = c >> 8;
  }
  return out;
};

/** What a .pbix holds: its report format, the model it uses (live connection), its pages. */
export async function pbixInfo(data: Uint8Array): Promise<PbixInfo> {
  const zip = await JSZip.loadAsync(data).catch(() => {
    throw new Error("This is not a Power BI file (.pbix).");
  });
  const layout = zip.file("Report/Layout");
  const pbir = Object.keys(zip.files).some((f) => f.startsWith("Report/definition/"));
  if (!layout && !pbir) throw new Error("This .pbix holds no report (a .pbit template, or a damaged file?).");
  const connections = zip.file("Connections") ? JSON.parse((await zip.file("Connections")!.async("string")).replace(/^﻿/, "")) : {};
  const remote = connections.RemoteArtifacts?.[0]?.DatasetId as string | undefined;
  const live = connections.Connections?.find((c: { PbiModelDatabaseName?: string; ConnectionString?: string }) => c.PbiModelDatabaseName || /pbiazure/i.test(c.ConnectionString ?? ""));
  const datasetId = (live?.PbiModelDatabaseName as string | undefined) ?? live?.ConnectionString?.match(/Initial Catalog=(?:sobe_wowvirtualserver-)?([0-9a-f-]{36})/i)?.[1] ?? remote;
  const pages = layout ? (JSON.parse(utf16(await layout.async("uint8array"))).sections?.length ?? 0) : Object.keys(zip.files).filter((f) => /^Report\/definition\/pages\/[^/]+\/page\.json$/.test(f)).length;
  return { format: layout ? "PBIR-Legacy" : "PBIR", datasetId, live: !!live && !zip.file("DataModel"), pages };
}

/**
 * What a .pbix shows, read without Power BI: its pages and their visuals (type, title, the fields they use), so
 * the content of a file sent in a chat can be described before changing it.
 */
export async function pbixSummary(data: Uint8Array) {
  const info = await pbixInfo(data);
  const zip = await JSZip.loadAsync(data);
  const fieldsOf = (node: unknown, out = new Set<string>()) => {
    if (Array.isArray(node)) node.forEach((n) => fieldsOf(n, out));
    else if (node && typeof node === "object") {
      const o = node as Json;
      for (const kind of ["Column", "Measure", "Aggregation", "HierarchyLevel"]) {
        const f = o[kind];
        if (f?.Property && (f.Expression?.SourceRef?.Entity || f.Expression?.SourceRef?.Source)) out.add(`${f.Expression.SourceRef.Entity ?? ""}[${f.Property}]`.replace(/^\[/, "["));
        else if (f?.Property) out.add(f.Property);
      }
      for (const v of Object.values(o)) fieldsOf(v, out);
    }
    return [...out];
  };
  const pages: { name: string; visuals: { type: string; title?: string; fields: string[] }[] }[] = [];
  const layout = zip.file("Report/Layout");
  if (layout) {
    const report: Json = JSON.parse(utf16(await layout.async("uint8array")));
    for (const s of report.sections ?? []) {
      const visuals = (s.visualContainers ?? []).flatMap((c: Json) => {
        const config: Json = JSON.parse(c.config ?? "{}");
        const single = config.singleVisual;
        if (!single) return [];
        const title = single.vcObjects?.title?.[0]?.properties?.text?.expr?.Literal?.Value as string | undefined;
        return [{ type: single.visualType as string, title: title?.replace(/^'|'$/g, ""), fields: (single.prototypeQuery?.Select ?? []).map((x: Json) => String(x.Name)) }];
      });
      pages.push({ name: s.displayName ?? s.name, visuals });
    }
  } else {
    const names = Object.keys(zip.files).filter((f) => /^Report\/definition\/pages\/[^/]+\/page\.json$/.test(f));
    for (const path of names) {
      const dir = path.replace(/page\.json$/, "");
      const page: Json = JSON.parse(await zip.file(path)!.async("string"));
      const visuals: { type: string; title?: string; fields: string[] }[] = [];
      for (const v of Object.keys(zip.files).filter((f) => f.startsWith(`${dir}visuals/`) && f.endsWith("/visual.json"))) {
        const visual: Json = JSON.parse(await zip.file(v)!.async("string"));
        if (!visual.visual) continue;
        const title = visual.visual.visualContainerObjects?.title?.[0]?.properties?.text?.expr?.Literal?.Value as string | undefined;
        visuals.push({ type: visual.visual.visualType, title: title?.replace(/^'|'$/g, ""), fields: fieldsOf(visual.visual.query) });
      }
      pages.push({ name: page.displayName ?? page.name, visuals });
    }
  }
  return { ...info, pageList: pages };
}

/** A .pbix without its report: the package and the live connection to the model (the report's files are put in it). */
function shellZip(datasetId: string) {
  const zip = new JSZip();
  zip.file("Version", toUtf16("1.32"));
  zip.file("[Content_Types].xml", `﻿<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="json" ContentType="" /><Override PartName="/Version" ContentType="" /><Override PartName="/Settings" ContentType="application/json" /><Override PartName="/Metadata" ContentType="application/json" /><Override PartName="/Connections" ContentType="" /></Types>`);
  zip.file("Settings", toUtf16(JSON.stringify({ Version: 4, ReportSettings: { ShowHiddenFields: true }, QueriesSettings: { TypeDetectionEnabled: true, RelationshipImportEnabled: true, Version: "2.150.405.0" } })));
  zip.file("Metadata", toUtf16(JSON.stringify({ Version: 5, AutoCreatedRelationships: [], CreatedFrom: "Cloud", CreatedFromRelease: "2026.11" })));
  zip.file("Connections", JSON.stringify({ Version: 2, Connections: [{ Name: "EntityDataSource", ConnectionString: `Data Source=pbiazure://api.powerbi.com;Initial Catalog=${datasetId};Identity Provider="https://login.microsoftonline.com/common, https://analysis.windows.net/powerbi/api, 7f67af8a-fedc-4b08-8b4e-37c4d127b6cf";Integrated Security=ClaimsToken`, ConnectionType: "pbiServiceLive", PbiModelVirtualServerName: "sobe_wowvirtualserver", PbiModelDatabaseName: datasetId }] }));
  return zip;
}

/** A report folder's files (PBIR or the old report.json, and its StaticResources) as a .pbix live-connected to the model, its own theme kept. */
export async function folderPbix(parts: Part[], datasetId: string): Promise<Uint8Array> {
  return withDefinition(await shellZip(datasetId).generateAsync({ type: "uint8array", compression: "DEFLATE" }), parts, { theme: false });
}

/**
 * A new empty report (one blank page) live-connected to a semantic model, as a .pbix: the starting point of a report
 * made from scratch (a chart answered in a chat). Not tied to a model's service id: Power BI resolves it from the dataset id.
 */
export async function blankPbix(datasetId: string): Promise<Uint8Array> {
  const zip = shellZip(datasetId);
  const page = crypto.randomUUID().replace(/-/g, "").slice(0, 20);
  const schema = (kind: string, version: string) => `https://developer.microsoft.com/json-schemas/fabric/item/report/definition/${kind}/${version}/schema.json`;
  zip.file("Report/definition/version.json", JSON.stringify({ $schema: schema("versionMetadata", "1.0.0"), version: "2.0.0" }));

  zip.file("Report/definition/report.json", JSON.stringify({ $schema: schema("report", "3.4.0"), themeCollection: { baseTheme: { name: "CY24SU10", reportVersionAtImport: { visual: "1.8.95", report: "2.0.95", page: "1.3.95" }, type: "SharedResources" } }, resourcePackages: [{ name: "SharedResources", type: "SharedResources", items: [{ name: "CY24SU10", path: "BaseThemes/CY24SU10.json", type: "BaseTheme" }] }], settings: { useStylableVisualContainerHeader: true, defaultDrillFilterOtherVisuals: true } }));
  zip.file("Report/StaticResources/SharedResources/BaseThemes/CY24SU10.json", JSON.stringify(baseTheme));
  zip.file("Report/definition/pages/pages.json", JSON.stringify({ $schema: schema("pagesMetadata", "1.1.0"), pageOrder: [page], activePageName: page }));
  zip.file(`Report/definition/pages/${page}/page.json`, JSON.stringify({ $schema: schema("page", "2.1.0"), name: page, displayName: "Page 1", displayOption: "FitToPage", width: 1280, height: 720 }));
  return themedPbix(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}

/**
 * Imports a .pbix into My workspace under a name of its own (replaced when imported again): the report the app
 * embeds and the Builder changes. Returns its id and its model's.
 */
export async function importPbix(file: Uint8Array, name: string, o: { theme?: boolean } = {}): Promise<Ref & { datasetId?: string; datasetGroupId?: string }> {
  const data = o.theme === false ? file : await themedPbix(file);
  const form = new FormData();
  form.append("file", new Blob([data as unknown as BlobPart]), `${name}.pbix`);
  const r = await request("powerbi", `/imports?datasetDisplayName=${encodeURIComponent(`${name}.pbix`)}&nameConflict=CreateOrOverwrite&skipReport=false`, { method: "POST", body: form });
  const body = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(`Power BI refused the file (${r.status}): ${body?.error?.message ?? body?.error?.code ?? JSON.stringify(body).slice(0, 300)}`);
  for (let i = 0; i < 130; i++) {
    // A report without data is often imported within two seconds.
    await new Promise((res) => setTimeout(res, i < 8 ? 400 : i < 16 ? 1000 : 2000));
    const state = await pbi(`/imports/${body.id}`);
    if (state.importState === "Failed") throw new Error(`Power BI could not import the file: ${state.error?.details ?? state.error?.code ?? "import failed"}. A report live-connected to a model needs the Build permission on it.`);
    if (state.importState === "Succeeded") {
      const report = state.reports?.[0];
      if (!report) throw new Error("The file was imported but holds no report.");
      const meta = await pbi(`/reports/${report.id}`);
      return { id: report.id, datasetId: meta.datasetId, datasetGroupId: meta.datasetWorkspaceId ?? undefined };
    }
  }
  throw new Error("The import into Power BI did not finish in 4 minutes.");
}

/** Removes the private copy (the item was removed from the Builder). */
export async function forgetPbixCopy(id: string) {
  await request("powerbi", `/reports/${id}`, { method: "DELETE" }).catch(() => undefined);
}

/** The report's current .pbix as Power BI exports it (the Fabric API does not serve the reports of My workspace). */
async function exportedPbix(report: Ref): Promise<Uint8Array> {
  const r = await request("powerbi", `${scope(report.groupId)}/reports/${report.id}/Export`);
  if (!r.ok) throw new Error(`Power BI refused to export the report (${r.status}): ${(await r.text()).slice(0, 200)}`);
  return new Uint8Array(await r.arrayBuffer());
}

/** The definition read from the exported .pbix: report.json (old format) or definition/ files (PBIR), and the static resources. */
export async function exportedDefinition(report: Ref): Promise<Part[]> {
  return pbixParts(await exportedPbix(report));
}

/** The definition files inside a .pbix (the old format's Layout as report.json). */
export async function pbixParts(data: Uint8Array): Promise<Part[]> {
  const zip = await JSZip.loadAsync(data);
  const parts: Part[] = [];
  const layout = zip.file("Report/Layout");
  if (layout) parts.push(textPart("report.json", utf16(await layout.async("uint8array"))));
  for (const [name, file] of Object.entries(zip.files)) {
    const m = name.match(/^Report\/((?:definition|StaticResources)\/.+)$/);
    if (m && !file.dir) parts.push({ path: m[1], payload: Buffer.from(await file.async("uint8array")).toString("base64"), payloadType: "InlineBase64" });
  }
  return parts;
}

/** Writes a definition into the report of My workspace: its exported .pbix with the new definition, imported again over it. */
export async function importDefinition(report: Ref, parts: Part[]) {
  const name = (await pbi(`${scope(report.groupId)}/reports/${report.id}`)).name as string;
  const out = await withDefinition(await exportedPbix(report), parts);
  const copy = await importPbix(out, name);
  if (copy.id !== report.id) throw new Error("Power BI created another report instead of replacing this one: the change was not applied to the report shown.");
}

/**
 * The dropped .pbix with the copy's current definition in it: the report's files replaced (old format: the
 * Layout; PBIR: Report/definition), the security bindings removed (Power BI Desktop refuses a changed file
 * that keeps them); the model and its connection as they were.
 */
export async function pbixWithDefinition(original: Uint8Array, copy: Ref): Promise<Uint8Array> {
  return withServiceModelId(await withDefinition(original, await anyReportDefinition(copy)), copy);
}

const connectionsOf = async (zip: JSZip) => {
  const file = zip.file("Connections");
  return file ? (JSON.parse((await file.async("string")).replace(/^\uFEFF/, "")) as { Connections?: { ConnectionType?: string; PbiServiceModelId?: number | null }[] }) : undefined;
};

/** The service's id of each model (by its dataset id) once known: a model's id never changes, it is asked once. */
const serviceModelIds = new Map<string, number>();
type Live = { ConnectionType?: string; ConnectionString?: string; PbiServiceModelId?: number | null; PbiModelDatabaseName?: string };

/** The model's id as the service's own export of the copy carries it. */
const idOfExport = async (copy: Ref) => (await connectionsOf(await JSZip.loadAsync(await exportedPbix(copy))))?.Connections?.find((c) => c.ConnectionType === "pbiServiceLive")?.PbiServiceModelId;

/**
 * The model's id as the service gives it to its own viewer (the report's exploration names its models): known as soon
 * as the report is imported, also when the export is refused or comes without it. Not a documented API: one source among others.
 */
async function idOfExploration(copy: Ref, datasetId: string) {
  const { embedUrl } = await pbi<{ embedUrl?: string }>(`${scope(copy.groupId)}/reports/${copy.id}`);
  const config = embedUrl && new URL(embedUrl).searchParams.get("config");
  const cluster = config ? (JSON.parse(Buffer.from(config, "base64").toString("utf8")) as { clusterUrl?: string }).clusterUrl : undefined;
  // The user's token goes to Power BI only.
  if (!cluster || !/^https:\/\/[\w.-]+\.analysis\.windows\.net\/?$/i.test(cluster)) return undefined;
  const r = await request("powerbi", `${cluster.replace(/\/$/, "")}/explore/reports/${copy.id}/modelsAndExploration?preferReadOnlySession=true`, { signal: AbortSignal.timeout(20_000) });
  if (!r.ok) return undefined;
  const { models } = (await r.json()) as { models?: { id?: number; dbName?: string }[] };
  return (models?.find((m) => m.dbName?.toLowerCase() === datasetId.toLowerCase()) ?? (models?.length === 1 ? models[0] : undefined))?.id;
}

/**
 * A report made from scratch (blankPbix) is live-connected to its model without the service's id for that model, which
 * Power BI Desktop requires in that form of connection ("Invalid connection properties": the file cannot be opened). The
 * id comes from the service (the export of the copy imported in My workspace, else its viewer) and is put in the
 * connection. When the service gives none, the connection takes the form Power BI projects have, which needs no id: the
 * model by its workspace and name (`model`). A file with its own model, or whose connection is complete, is returned
 * unchanged. Never a file Desktop refuses: without anything of this, it is an error.
 */
export async function withServiceModelId(data: Uint8Array, copy: Ref, model?: { name: string; workspace?: string }, waits = [0, 2_000, 6_000]): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  if (zip.file("DataModel")) return data;
  const connections = await connectionsOf(zip);
  const live = connections?.Connections?.find((c) => c.ConnectionType === "pbiServiceLive") as Live | undefined;
  if (!connections || !live || typeof live.PbiServiceModelId === "number") return data;
  const key = String(live.PbiModelDatabaseName);
  // A report just imported is not always exportable at once (or exported without the id yet): asked a few times.
  for (const wait of waits) {
    if (serviceModelIds.has(key)) break;
    if (wait) await new Promise((r) => setTimeout(r, wait));
    const id = (await idOfExport(copy).catch(() => undefined)) ?? (await idOfExploration(copy, key).catch(() => undefined));
    if (typeof id === "number") serviceModelIds.set(key, id);
  }
  const id = serviceModelIds.get(key);
  if (id !== undefined) live.PbiServiceModelId = id;
  else if (model) {
    live.ConnectionType = "pbiServiceXmlaStyleLive";
    live.ConnectionString = `Data Source="powerbi://api.powerbi.com/v1.0/myorg/${model.workspace ?? "me"}";Initial Catalog="${model.name.replace(/"/g, '""')}";Integrated Security=ClaimsToken`;
    live.PbiServiceModelId = null;
  } else throw new Error("Power BI did not give the model's id, without which Power BI Desktop cannot open the file: try again in a minute.");
  zip.file("Connections", JSON.stringify(connections));
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Whether Power BI Desktop can open the file's connection: a live connection carries the service's model id. */
export async function opensInDesktop(data: Uint8Array) {
  const zip = await JSZip.loadAsync(data);
  if (zip.file("DataModel")) return true;
  const live = (await connectionsOf(zip))?.Connections?.find((c) => c.ConnectionType === "pbiServiceLive");
  return !live || typeof live.PbiServiceModelId === "number";
}

export async function withDefinition(original: Uint8Array, parts: Part[], o: { theme?: boolean } = {}): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(original);
  const report = parts.find((p) => p.path === "report.json");
  const remove = (prefix: string) => Object.keys(zip.files).filter((f) => f === prefix || f.startsWith(`${prefix}/`)).forEach((f) => zip.remove(f));
  if (report) {
    remove("Report/definition");
    zip.file("Report/Layout", toUtf16(partText(report)));
  } else {
    remove("Report/definition");
    zip.remove("Report/Layout");
    for (const p of parts.filter((x) => x.path.startsWith("definition/"))) zip.file(`Report/${p.path}`, Buffer.from(p.payload, "base64"));
  }
  for (const p of parts.filter((x) => x.path.startsWith("StaticResources/"))) zip.file(`Report/${p.path}`, Buffer.from(p.payload, "base64"));
  zip.remove("SecurityBindings");
  if (o.theme !== false) await applyTheme(zip);
  const types = zip.file("[Content_Types].xml");
  if (types) {
    let xml = (await types.async("string")).replace(/<Override PartName="\/SecurityBindings"[^>]*\/>/, "");
    if (report && !/PartName="\/Report\/Layout"/.test(xml)) xml = xml.replace("</Types>", '<Override PartName="/Report/Layout" ContentType="" /></Types>');
    if (!report) xml = xml.replace(/<Override PartName="\/Report\/Layout"[^>]*\/>/, "");
    if (!/Extension="json"/.test(xml)) xml = xml.replace(/(<Types[^>]*>)/, '$1<Default Extension="json" ContentType="" />');
    zip.file("[Content_Types].xml", xml);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
