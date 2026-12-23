/**
 * The app's documents made and exported as files of a project: a new trainer view, report folder, presentation, Excel
 * file, CSV, analysis or markdown note ("New document" on the screen, create_document for the assistant), and the
 * Office / Power BI file of a document (a presentation as .pptx or .pdf, an analysis as .xlsx, a report as .pbix).
 */
import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { baseName, fileName, folderOf, kindOf, newPath, type NewKind } from "@shared/files";
import { currentUserId, row } from "../db";
import { allowedSql } from "../library/access";
import type { DatasetRow } from "../library/datasets";
import type { ReportRow } from "../library/reports";
import { analysisXlsx } from "../analysis/xlsx";
import { folderFiles, folderReportPbix, newReportFiles, pbixFolderFiles, reportOfFolder, writeNewFolder } from "../folders/report";
import { projectDeck } from "../presenter/deck";
import { parseSlides, templateOf, viewProblems, zoneKeys } from "@shared/slides";
import { MAX_LIVE } from "../slides/live";
import { deckPdf, deckPptx, lateVisuals } from "../slides/render";
import { zonesOf } from "../slides/zones";
import { trainerOf, writeTrainer } from "../trainer/view";
import { newBook } from "../workbook/engine";
import { freeName, resolvePath, type ProjectRow } from "./index";

export type NewDocument = { type: NewKind; name: string; folder?: string; report_id?: number; page?: string; dataset_id?: number; from?: string; text?: string };

const visible = <T>(table: "report" | "dataset", id: number | undefined, what: string) => {
  const r = id ? row<T>(`SELECT * FROM ${table} WHERE id = ? AND (public = 1 OR owner_id = ?)${allowedSql(table)}`, id, currentUserId()) : undefined;
  if (!r) throw Object.assign(new Error(id ? `No ${what} ${id} in the library.` : `Choose a ${what} of the library (${table}_id).`), { status: 400 });
  return r;
};

/** Where a new document goes: its path (never an existing one). */
export const documentPath = (project: ProjectRow, d: Pick<NewDocument, "type" | "name" | "folder">) => freeName(project, newPath(d.type, d.name, d.folder ?? ""));

export async function createDocument(project: ProjectRow, d: NewDocument, path: string) {
  const abs = resolvePath(project, path);
  await mkdir(dirname(abs), { recursive: true });
  if (d.type === "trainer") {
    const r = visible<ReportRow>("report", d.report_id, "report");
    if (!r.pbi_id) throw new Error("This report has no Power BI link.");
    await writeTrainer(project, path, trainerOf(r, d.page));
  } else if (d.type === "builder") {
    if (d.from) {
      const data = await readFile(resolvePath(project, d.from));
      if (!/\.pbix$/i.test(d.from)) throw new Error("from: a .pbix file of the project.");
      await writeNewFolder(abs, await pbixFolderFiles(new Uint8Array(data)));
    } else {
      const m = visible<DatasetRow>("dataset", d.dataset_id, "semantic model");
      const { files, pbip } = await newReportFiles(baseName(path), m);
      await writeNewFolder(abs, files);
      // Power BI Desktop opens the report by this file, next to its folder.
      const pointer = join(dirname(abs), pbip.path);
      if (!existsSync(pointer)) await writeFile(pointer, pbip.text.replace(/"path": "[^"]*"/, `"path": ${JSON.stringify(fileName(path))}`));
    }
    reportOfFolder(abs);
  } else if (d.type === "excel") await newBook(abs);
  else await writeFile(abs, d.text ?? { presenter: `template: cover\n# ${d.name}\n## \n`, csv: "", analysis: `# ${d.name}\n`, markdown: `# ${d.name}\n` }[d.type]);
  return path;
}

/** The files a new document writes (for its version): a report also has its .pbip. */
export const documentFiles = (d: Pick<NewDocument, "type">, path: string) => (d.type === "builder" ? [path, `${path.replace(/\.Report$/i, "")}.pbip`] : [path]);

export type ExportFormat = "pptx" | "pdf" | "xlsx" | "pbix";
const MIME: Record<ExportFormat, string> = {
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation", pdf: "application/pdf",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", pbix: "application/octet-stream",
};

/** How a presentation's Power BI views are exported: the live report (Power BI's add-in), or its picture. */
export type PowerBiViews = "live" | "pictures";

/** A document as an Office or Power BI file. */
export async function exportDocument(project: ProjectRow, path: string, format?: ExportFormat, views: PowerBiViews = "live"): Promise<{ name: string; type: string; data: Uint8Array; /** What to know about the file (a view not finished…). */ warnings: string[] }> {
  const warnings: string[] = [];
  const kind = kindOf(path, !fileName(path).includes("."));
  const can: Partial<Record<typeof kind, ExportFormat[]>> = { presenter: ["pptx", "pdf"], analysis: ["xlsx"], builder: ["pbix"] };
  const f = format ?? can[kind]?.[0];
  if (!f || !can[kind]?.includes(f)) throw Object.assign(new Error(`${path} cannot be exported${format ? ` as ${format}` : ""} (a presentation: pptx, pdf; an analysis: xlsx; a report folder: pbix).`), { status: 400 });
  const make = async () => {
    if (kind === "presenter") {
      const deck = await projectDeck(project, path);
      const slides = parseSlides(deck.markdown);
      const data = f === "pdf" ? await deckPdf(deck.markdown, deck.templates) : await deckPptx(deck.markdown, deck.templates, deck.title, { live: views === "live" });
      warnings.push(...lateVisuals(slides));
      const count = slides.filter((c) => c.powerbi.length || c.views.length).length;
      if (f === "pptx" && views === "live" && count > MAX_LIVE) warnings.push(`${count} slides hold a live Power BI view: Microsoft advises ${MAX_LIVE} at most in a presentation, it may be slow to open`);
      return data;
    }
    if (kind === "analysis") return analysisXlsx(project, await readFile(resolvePath(project, path), "utf8"), baseName(path));
    const r = reportOfFolder(resolvePath(project, path));
    return folderReportPbix(r.id, await folderFiles(r));
  };
  return { name: `${baseName(path)}.${f}`, type: MIME[f], data: new Uint8Array(await make()), warnings };
}

/** The exported file written next to its document (an earlier export of the same name is replaced). */
export async function exportTo(project: ProjectRow, path: string, format?: ExportFormat, to?: string, views?: PowerBiViews) {
  const e = await exportDocument(project, path, format, views);
  const target = to ?? [folderOf(path), e.name].filter(Boolean).join("/");
  await mkdir(dirname(resolvePath(project, target)), { recursive: true });
  await writeFile(resolvePath(project, target), e.data);
  return { target, warnings: e.warnings };
}

/** What is wrong in the slides that explain a report (shared/slides.ts, viewProblems), by slide. */
export async function deckViewProblems(deck: Awaited<ReturnType<typeof projectDeck>>, numbers?: number[]): Promise<string[]> {
  const slides = parseSlides(deck.markdown).map((c, i) => ({ c, n: i + 1 })).filter(({ n }) => !numbers || numbers.includes(n));
  const zones = await zonesOf(slides.flatMap(({ c }) => zoneKeys(c)));
  return slides.flatMap(({ c, n }) => viewProblems(templateOf(deck.templates, c.template), c, zones).map((p) => `slide ${n}: ${p}`));
}
