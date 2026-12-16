/** The files a Teams answer attaches, made from the rows when it is sent (the document as it is then). */
import { analysisXlsx } from "../analysis/xlsx";
import { reportPbix, reportWritten } from "../elements/report";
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
  const r = row<{ name: string }>("SELECT name FROM report WHERE id = ? AND kind = 'pbix'", request.id);
  if (!r) throw new Error("Builder report not found.");
  await reportWritten(request.id).catch(() => undefined);
  return { name: `${safe(r.name)}.pbix`, data: await reportPbix(request.id), type: "application/octet-stream" };
}
