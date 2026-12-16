/** Definitions through the Fabric API: semantic models as TMDL (read), reports as PBIR or PBIR-Legacy (read and written whole). */
import type { Ref } from "@shared/types";
import { fabric, workspaceId } from "../ms/api";

export type ModelFile = { path: string; text: string };
export type Part = { path: string; payload: string; payloadType: string };

export const decode = (payload: string) => Buffer.from(payload, "base64").toString("utf8");
export const encode = (text: string) => Buffer.from(text, "utf8").toString("base64");
export const partText = (p: Part) => decode(p.payload);
export const textPart = (path: string, text: string): Part => ({ path, payload: encode(text), payloadType: "InlineBase64" });

export async function readModelFiles(datasetId: string, groupId?: string): Promise<ModelFile[]> {
  const result = await fabric(`/workspaces/${await workspaceId(groupId)}/semanticModels/${datasetId}/getDefinition?format=TMDL`, "POST");
  return result.definition.parts.filter((p: Part) => p.path !== ".platform").map((p: Part) => ({ path: p.path, text: decode(p.payload) }));
}

/** A report's definition in PBIR format (refused for reports not editable, or with an encrypted sensitivity label). */
export async function reportDefinition(report: Ref): Promise<Part[]> {
  const ws = await workspaceId(report.groupId);
  const result = await fabric(`/workspaces/${ws}/reports/${report.id}/getDefinition?format=PBIR`, "POST").catch((e) => {
    throw new Error(`The report definition is not readable in PBIR format (${e instanceof Error ? e.message : e}). You need to be able to edit the report; a report saved in the old format must be saved once from Power BI.`);
  });
  return result.definition.parts.filter((p: Part) => p.path !== ".platform");
}

/** Reports of My workspace are not served by the Fabric API: their .pbix is exported and imported instead (pbix.ts). */
const personal = (report: Ref) => !report.groupId && !report.appId;

/** The definition in whatever format the report is saved in (PBIR-Legacy reports cannot be converted to PBIR). */
export async function anyReportDefinition(report: Ref): Promise<Part[]> {
  const ws = await workspaceId(report.groupId);
  const result = await fabric(`/workspaces/${ws}/reports/${report.id}/getDefinition`, "POST").catch(async (e) => {
    if (!personal(report)) throw e;
    return { definition: { parts: await (await import("./pbix")).exportedDefinition(report) } };
  });
  return result.definition.parts.filter((p: Part) => p.path !== ".platform");
}

export async function writeReportDefinition(report: Ref, parts: Part[]) {
  try {
    await fabric(`/workspaces/${await workspaceId(report.groupId)}/reports/${report.id}/updateDefinition`, "POST", { definition: { parts } });
  } catch (e) {
    if (!personal(report)) throw e;
    await (await import("./pbix")).importDefinition(report, parts);
  }
}
