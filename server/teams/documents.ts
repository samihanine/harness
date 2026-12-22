/** The files a Teams answer attaches, made when it is sent (the document as it is then, in the chat's folder). */
import { readFile } from "node:fs/promises";
import { fileName, kindOf } from "@shared/files";
import type { MessengerCapabilities } from "@shared/messenger";
import { typeOf } from "@/tools/files/files";
import { projectRow, resolvePath } from "../projects";
import { exportDocument } from "../projects/documents";

/** A document of the chat's folder. */
export type AttachmentRequest = { projectId: number; path: string };
export type AttachmentData = { name: string; data: Uint8Array; type: string };

/** The ability a document needs (undefined: any assistant that makes documents). */
export function capabilityOf(path: string): keyof MessengerCapabilities | undefined {
  const kind = kindOf(path, !fileName(path).includes("."));
  if (kind === "builder" || /\.pbix$/i.test(path)) return "powerbi";
  if (kind === "presenter" || /\.pptx$/i.test(path)) return "powerpoint";
  if (kind === "excel" || kind === "csv" || kind === "analysis") return "excel";
  return undefined;
}

export async function attachmentData(a: AttachmentRequest): Promise<AttachmentData> {
  const project = projectRow(a.projectId);
  const kind = kindOf(a.path, /\.Report$/i.test(a.path));
  if (kind === "presenter" || kind === "analysis" || kind === "builder") return exportDocument(project, a.path);
  return { name: fileName(a.path), data: new Uint8Array(await readFile(resolvePath(project, a.path))), type: typeOf(a.path) };
}
