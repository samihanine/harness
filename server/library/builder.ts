/**
 * Builder reports (`kind` "pbix"): a dropped .pbix, or a blank one live-connected to a semantic model of the library.
 * The file is kept (.local/pbix/<id>.pbix: the downloads are made from it with the rows' definition), imported
 * privately into the user's My workspace (the copy the screen embeds and the AI changes through the rows), and read as
 * rows. Its model is the library's (added when it is not there yet).
 */
import { mkdir } from "node:fs/promises";
import { blankPbix, importPbix, pbixInfo, pbixParts, themedPbix, withServiceModelId } from "../pbi/pbix";
import { isLegacy, legacyToPbir } from "../pbi/legacy";
import { project } from "../pbi/rows";
import { currentUserId, row, run, sqlite } from "../db";
import { importName, PBIX_DIR, pbixFile } from "../elements/report";
import { addDataset, datasetByPbi, datasetRow } from "./datasets";
import { writeReportRows } from "./reports";

/** A Builder report from a .pbix: returns its row id. */
export async function createPbixReport(bytes: Uint8Array, name: string, o: { description?: string; status?: (label: string) => void } = {}): Promise<number> {
  const info = await pbixInfo(bytes);
  const userId = currentUserId();
  const title = name.replace(/\.pbix$/i, "").trim() || "Report";
  const id = sqlite
    .query<{ id: number }, any[]>("INSERT INTO report (name, description, kind, detail, format, live, owner_id, public) VALUES (?, ?, 'pbix', 'definition', ?, ?, ?, 0) RETURNING id")
    .get(title, o.description ?? null, info.format, info.live ? 1 : 0, userId)!.id;
  try {
    o.status?.("Importing the report into your My workspace…");
    const copy = await importPbix(bytes, importName(title, id));
    // The file kept is the themed one, with the service's model id (Power BI Desktop opens it).
    const kept = await withServiceModelId(await themedPbix(bytes), copy);
    await mkdir(PBIX_DIR, { recursive: true });
    await Bun.write(pbixFile(id), kept);
    // Its model: the library's, else added (a model the user cannot read leaves the report without one).
    const pbiDataset = info.live ? (info.datasetId ?? copy.datasetId) : copy.datasetId;
    const datasetId = pbiDataset ? (datasetByPbi(pbiDataset)?.id ?? (await addDataset("", { ref: { id: pbiDataset, groupId: info.live ? undefined : copy.datasetGroupId }, public: !!info.live }).catch(() => undefined))) : undefined;
    run("UPDATE report SET pbi_id = ?, workspace_id = NULL, pbi_dataset_id = ?, pbi_dataset_workspace_id = ?, dataset_id = ?, refreshed_at = CURRENT_TIMESTAMP WHERE id = ?", copy.id, copy.datasetId ?? null, copy.datasetGroupId ?? null, datasetId ?? null, id);
    o.status?.("Reading the report…");
    const parts = await pbixParts(kept);
    writeReportRows(id, project(isLegacy(parts) ? legacyToPbir(parts).parts : parts));
    return id;
  } catch (e) {
    run("DELETE FROM report WHERE id = ?", id);
    throw e;
  }
}

/** A blank Builder report on a semantic model of the library (one empty page). */
export async function createBlankReport(datasetId: number, name: string, o: { status?: (label: string) => void } = {}) {
  const d = datasetRow(datasetId);
  if (!d || !(d.public || d.owner_id === currentUserId())) throw new Error(`No semantic model ${datasetId}.`);
  return createPbixReport(await blankPbix(d.pbi_id), name, o);
}

/** Whether a report is one of the user's Builder reports. */
export const ownPbixReport = (id: number) => !!row("SELECT 1 FROM report WHERE id = ? AND kind = 'pbix' AND owner_id = ?", id, currentUserId());
