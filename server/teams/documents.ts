/** The files a Teams answer attaches, made when it is sent (the document as it is then: rows, or a report's folder). */
import { analysisXlsx } from "../analysis/xlsx";
import { folderFiles, folderReport, folderReportPbix } from "../folders/report";
import { presentationDeck } from "../presenter/deck";
import { deckPptx } from "../slides/render";
import { row } from "../db";

export type AttachmentRequest = { kind: "report" | "presentation" | "analysis"; id: number };
export type AttachmentData = { name: string; data: Uint8Array; type: string };

const safe = (s: string) => s.replace(/[\\/:*?"<>|]/g, "_").slice(0, 120);

export async function attachmentData(request: AttachmentRequest): Promise<AttachmentData> {
  if (request.kind === "analysis") {
    const a = row<{ title: string }>("SELECT title FROM analysis WHERE id = ?", request.id);
    if (!a) throw new Error("Analysis not found.");
    return { name: `${safe(a.title)}.xlsx`, data: await analysisXlsx(request.id), type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };
  }
  if (request.kind === "presentation") {
    const deck = presentationDeck(request.id);
    return { name: `${safe(deck.title)}.pptx`, data: await deckPptx(deck.markdown, deck.templates, deck.title), type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" };
  }
  const r = folderReport(request.id);
  if (!r || r.kind !== "pbix" || r.folder_place !== "server") throw new Error("Builder report not found.");
  return { name: `${safe(r.name)}.pbix`, data: await folderReportPbix(r.id, await folderFiles(r)), type: "application/octet-stream" };
}
