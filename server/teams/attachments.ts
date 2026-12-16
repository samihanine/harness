/**
 * The files people send in the chat: pictures, GIFs, Excel workbooks, Power BI reports (.pbix) and PowerPoint decks
 * (several in one message). Each kind is read for the assistant as text and pictures: a picture as itself, a GIF as a few of
 * its frames, a workbook as its sheets' cells, a .pbix as its pages and visuals, a deck as its slides' texts (and pictures).
 */
import ExcelJS from "exceljs";
import { gifFrames, rasterize } from "../capture/browser";
import { pbixSummary } from "../pbi/pbix";
import { Pptx } from "../pptx/ooxml";
import { saveFile } from "../files";
import { slidePictures } from "../pptx/render";

export type AttachmentKind = "image" | "gif" | "excel" | "powerbi" | "powerpoint";
export type ReadOutput = { text: string; images?: { mediaType: string; data: string }[] };

const KINDS: [AttachmentKind, RegExp][] = [
  ["gif", /\.gif$/i],
  ["image", /\.(png|jpe?g|webp|bmp|svg)$/i],
  ["excel", /\.(xlsx|xlsm|csv)$/i],
  ["powerbi", /\.pbix$/i],
  ["powerpoint", /\.pptx$/i],
];
/** What kind of file a name is, or nothing when the assistant cannot read it. */
export const kindOf = (name: string | undefined) => KINDS.find(([, pattern]) => name && pattern.test(name))?.[0];
export const MAX_BYTES = 100 * 1024 * 1024;

const png = (bytes: Uint8Array) => ({ mediaType: "image/png", data: Buffer.from(bytes).toString("base64") });
const MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", webp: "image/webp", bmp: "image/bmp", svg: "image/svg+xml" };

const cell = (v: ExcelJS.CellValue): string => {
  if (v == null) return "";
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === "object") {
    if ("result" in v) return cell(v.result as ExcelJS.CellValue);
    if ("richText" in v) return v.richText.map((t) => t.text).join("");
    if ("text" in v) return String(v.text);
    if ("error" in v) return String(v.error);
  }
  return String(v).replace(/[\t\r\n]+/g, " ");
};

/** A workbook's sheets: their size, then the first rows (tab-separated, row numbers first) of the one asked for, or of each. */
async function readWorkbook(name: string, data: Uint8Array, o: { sheet?: string; rows?: number; from?: number }): Promise<ReadOutput> {
  const book = new ExcelJS.Workbook();
  if (/\.csv$/i.test(name)) await book.csv.read(new (await import("node:stream")).Readable({ read() { this.push(Buffer.from(data)); this.push(null); } }));
  else await book.xlsx.load(Buffer.from(data) as unknown as ArrayBuffer);
  const max = Math.min(o.rows ?? 40, 500);
  const from = Math.max(1, o.from ?? 1);
  const sheets = book.worksheets.filter((s) => !o.sheet || s.name.toLowerCase() === o.sheet.toLowerCase());
  if (!sheets.length) throw new Error(`No sheet "${o.sheet}": the workbook has ${book.worksheets.map((s) => `"${s.name}"`).join(", ")}.`);
  const parts = [`Workbook "${name}": ${book.worksheets.map((s) => `${s.name} (${s.actualRowCount} rows × ${s.actualColumnCount} columns)`).join("; ")}.`];
  // One sheet shown in full when asked, else a short look at each (the rows budget shared).
  const each = o.sheet || sheets.length === 1 ? max : Math.min(max, Math.max(8, Math.floor(max / sheets.length)));
  for (const sheet of sheets) {
    const lines: string[] = [];
    let last = 0;
    sheet.eachRow({ includeEmpty: false }, (row, n) => {
      if (n < from || lines.length >= each) return;
      last = n;
      lines.push(`${n}\t${Array.from({ length: Math.min(sheet.actualColumnCount, 30) }, (_, i) => cell(row.getCell(i + 1).value)).join("\t")}`);
    });
    parts.push(`## ${sheet.name}${sheet.actualRowCount > from - 1 + lines.length ? ` (rows ${from}-${last} of ${sheet.actualRowCount}: the next ones with from=${last + 1}; to work on the whole file, import it with import_message_file)` : ""}\n${lines.join("\n")}`);
  }
  return { text: parts.join("\n\n") };
}

async function readDeck(name: string, data: Uint8Array, o: { slides?: number[] }): Promise<ReadOutput> {
  const deck = await Pptx.load(data);
  const slides = await deck.structure();
  const shown = slides.filter((s) => !o.slides?.length || o.slides.includes(s.number));
  const text = shown
    .map((s) => `## Slide ${s.number} (${s.layout})\n${s.shapes.filter((x) => x.text || x.rows).map((x) => `- ${x.name}${x.placeholder ? ` [${x.placeholder}]` : ""}: ${(x.rows ? x.rows.map((r) => r.join(" | ")).join(" / ") : x.text)!.replace(/\n/g, " / ")}`).join("\n")}${s.notes ? `\nNotes: ${s.notes}` : ""}`)
    .join("\n\n");
  // Pictures of the slides asked for (a few): drawn through OneDrive, so only when it works.
  let images: ReadOutput["images"];
  const want = (o.slides?.length ? o.slides : slides.slice(0, 3).map((s) => s.number)).slice(0, 4);
  try {
    images = (await slidePictures(data, want)).map(png);
  } catch {
    images = undefined;
  }
  // Kept as a file of the app: read_powerpoint reads its look (shapes in inches, pictures) to recreate it as layouts.
  const kept = await saveFile(data, name, "application/vnd.openxmlformats-officedocument.presentationml.presentation").catch(() => undefined);
  return { text: `Presentation "${name}": ${slides.length} slides.${kept ? ` Its look (shapes, places, pictures): read_powerpoint with file "${kept.id}".` : ""}\n\n${text}`, images };
}

async function readReport(name: string, data: Uint8Array): Promise<ReadOutput> {
  const info = await pbixSummary(data);
  const pages = info.pageList.map((p) => `## ${p.name}\n${p.visuals.map((v) => `- ${v.type}${v.title ? ` "${v.title}"` : ""}${v.fields.length ? `: ${v.fields.slice(0, 12).join(", ")}` : ""}`).join("\n") || "(no visual)"}`);
  return { text: `Power BI file "${name}": ${info.format}, ${info.live ? "live-connected to a semantic model" : "with its own model"}${info.datasetId ? ` (${info.datasetId})` : ""}, ${info.pages} page(s).\n\n${pages.join("\n\n")}\n\nTo change this file, make a Builder report of it (import_message_file with this message id and file name).` };
}

/** A file read for the assistant. Options: `sheet` and `rows` for a workbook, `slides` (numbers) for a deck. */
export async function readFile(file: { name: string; data: Uint8Array }, o: { sheet?: string; rows?: number; from?: number; slides?: number[] } = {}): Promise<ReadOutput> {
  const kind = kindOf(file.name);
  if (!kind) throw new Error(`"${file.name}" cannot be read: the assistant reads pictures, GIFs, Excel (.xlsx, .csv), Power BI (.pbix) and PowerPoint (.pptx) files.`);
  if (file.data.length > MAX_BYTES) throw new Error(`"${file.name}" is too big (${Math.round(file.data.length / 1e6)} MB, the limit is ${MAX_BYTES / 1e6} MB).`);
  if (kind === "excel") return readWorkbook(file.name, file.data, o);
  if (kind === "powerpoint") return readDeck(file.name, file.data, o);
  if (kind === "powerbi") return readReport(file.name, file.data);
  if (kind === "gif") {
    const frames = await gifFrames(file.data, 4);
    return { text: `GIF "${file.name}": ${frames.length} frame(s) shown, in order.`, images: frames.map(png) };
  }
  const ext = file.name.split(".").pop()!.toLowerCase();
  const big = file.data.length > 1_500_000 || !/^(png|jpe?g)$/.test(ext);
  return { text: `Picture "${file.name}".`, images: [big ? png(await rasterize(file.data, MIME[ext] ?? "image/png", 1600)) : { mediaType: MIME[ext], data: Buffer.from(file.data).toString("base64") }] };
}
