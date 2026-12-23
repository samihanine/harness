/**
 * A report or a model from its ids (a link): its name, its model and where that model lives. A report of an
 * app or shared with the user is found by trying each place; its model's workspace is the report's
 * `datasetWorkspaceId` (an app's report sits in the app, its model in the app's workspace).
 */
import type { DatasetRef, Ref, ReportRef } from "@shared/types";
import { pbi, scope } from "../ms/api";
import { reportCatalog, datasetCatalog, discoverReport, discoverDataset } from "./catalog";

export async function resolveReport(r: Ref): Promise<ReportRef> {
  const known = (await reportCatalog().catch(() => [])).find((x) => x.id === r.id);
  const tries = [
    r.appId && (() => pbi(`/apps/${r.appId}/reports/${r.id}`)),
    r.groupId && (() => pbi(`/groups/${r.groupId}/reports/${r.id}`)),
    known?.appId && (() => pbi(`/apps/${known.appId}/reports/${r.id}`)),
    known?.groupId && (() => pbi(`/groups/${known.groupId}/reports/${r.id}`)),
    () => pbi(`/reports/${r.id}`),
  ].filter(Boolean) as (() => Promise<any>)[];
  let meta: any;
  for (const t of tries) if ((meta = await t().catch(() => undefined))) break;
  const at = { id: r.id, groupId: r.groupId ?? known?.groupId, appId: r.appId ?? known?.appId };
  // Not readable by the API (shared to the user only): it can still be embedded by its id.
  if (!meta) return { ...at, name: known?.name ?? `Report ${r.id.slice(0, 8)}`, datasetId: known?.datasetId, access: "view" };
  // A report of My workspace can sit on a model of another workspace: the model's workspace is looked up.
  const datasetGroupId: string | undefined =
    meta.datasetWorkspaceId ??
    (meta.datasetId ? (await pbi(`/datasets/${meta.datasetId}`).catch(() => undefined))?.workspaceId : undefined) ??
    (meta.datasetId ? (await datasetCatalog().catch(() => [])).find((d) => d.id === meta.datasetId)?.groupId : undefined) ??
    (at.appId ? undefined : at.groupId);
  if (at.appId) discoverReport({ id: r.id, name: meta.name, appId: at.appId, workspace: "App", datasetId: meta.datasetId, webUrl: meta.webUrl });
  return { ...at, name: meta.name, datasetId: meta.datasetId, datasetGroupId: datasetGroupId ?? undefined, webUrl: meta.webUrl, embedUrl: meta.embedUrl };
}

export async function resolveDataset(r: { id: string; groupId?: string }): Promise<DatasetRef> {
  let meta = await pbi(`${scope(r.groupId)}/datasets/${r.id}`).catch(() => pbi(`/datasets/${r.id}`).catch(() => undefined));
  let found: string | undefined;
  if (!meta) {
    // Not in the workspace of the link (a report of My workspace on a model elsewhere): searched in all the user's workspaces.
    found = (await datasetCatalog().catch(() => [])).find((d) => d.id === r.id)?.groupId;
    meta = await pbi(`${scope(found)}/datasets/${r.id}`).catch(() => ({ name: `Model ${r.id.slice(0, 8)}` }));
  }
  const groupId = found ?? r.groupId ?? meta.workspaceId ?? (await datasetCatalog().catch(() => [])).find((d) => d.id === r.id)?.groupId ?? undefined;
  discoverDataset({ id: r.id, name: meta.name, groupId, workspace: groupId ? "Workspace" : "Shared" });
  return { id: r.id, groupId, name: meta.name };
}
