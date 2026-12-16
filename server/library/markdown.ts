/**
 * Documents as markdown for the AI (resources): PDF (text by lines, bigger text as headings), Word (headings, lists,
 * tables), Excel / CSV (each sheet as a table, whole), PowerPoint (each slide's texts), text, markdown, HTML, JSON.
 * The whole document is kept, however long: a resource is read entire.
 */
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { Pptx } from "../pptx/ooxml";

export const READABLE = /\.(pdf|docx|xlsx|xlsm|csv|pptx|txt|md|markdown|json|html?|xml|tsv)$/i;

const table = (rows: string[][]) => {
  if (!rows.length) return "";
  const width = Math.max(...rows.map((r) => r.length));
  const clean = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ").trim();
  const line = (r: string[]) => `| ${Array.from({ length: width }, (_, i) => clean(r[i] ?? "")).join(" | ")} |`;
  return [line(rows[0]), `| ${Array(width).fill("---").join(" | ")} |`, ...rows.slice(1).map(line)].join("\n");
};

async function pdf(data: Uint8Array) {
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const doc = await pdfjs.getDocument({ data, useWorkerFetch: false, useSystemFonts: false }).promise;
  const pages: string[] = [];
  const sizes: number[] = [];
  const all: { y: number; size: number; text: string; page: number }[][] = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const content = await (await doc.getPage(n)).getTextContent();
    // Items of one line share a y: joined, with their largest size.
    const lines: { y: number; size: number; text: string; page: number }[] = [];
    for (const it of content.items as { str: string; transform: number[]; hasEOL?: boolean }[]) {
      const y = Math.round(it.transform[5]);
      const size = Math.abs(it.transform[3]);
      const last = lines.at(-1);
      if (last && Math.abs(last.y - y) < 2) {
        last.text += it.str;
        last.size = Math.max(last.size, size);
      } else if (it.str.trim()) lines.push({ y, size, text: it.str, page: n });
      if (it.str.trim()) sizes.push(size);
    }
    all.push(lines);
  }
  sizes.sort((a, b) => a - b);
  const body = sizes[Math.floor(sizes.length / 2)] ?? 10;
  for (const lines of all) {
    const out: string[] = [];
    for (const l of lines) {
      const t = l.text.replace(/\s+/g, " ").trim();
      if (!t) continue;
      if (l.size > body * 1.6 && t.length < 120) out.push(`\n# ${t}\n`);
      else if (l.size > body * 1.2 && t.length < 160) out.push(`\n## ${t}\n`);
      else out.push(t);
    }
    pages.push(out.join("\n").replace(/\n{3,}/g, "\n\n").trim());
  }
  return pages.map((p, i) => (pages.length > 1 ? `<!-- page ${i + 1} -->\n${p}` : p)).join("\n\n");
}

async function docx(data: Uint8Array) {
  const zip = await JSZip.loadAsync(data);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) throw new Error("Not a Word document");
  const doc = new DOMParser().parseFromString(xml, "text/xml");
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const kids = (n: any, name: string) => Array.from(n.childNodes as ArrayLike<any>).filter((c: any) => c.localName === name);
  const textOf = (n: any): string => {
    let s = "";
    for (const r of Array.from(n.getElementsByTagNameNS(W, "r") as ArrayLike<any>)) {
      const bold = r.getElementsByTagNameNS(W, "b").length > 0;
      const t = Array.from(r.childNodes as ArrayLike<any>).map((c: any) => (c.localName === "t" ? c.textContent : c.localName === "tab" ? "\t" : c.localName === "br" ? "\n" : "")).join("");
      s += bold && t.trim() ? `**${t}**` : t;
    }
    return s.replace(/\*\*\*\*/g, "");
  };
  const out: string[] = [];
  const body = doc.getElementsByTagNameNS(W, "body")[0];
  for (const n of Array.from(body.childNodes as ArrayLike<any>)) {
    if (n.localName === "p") {
      const style = n.getElementsByTagNameNS(W, "pStyle")[0]?.getAttributeNS(W, "val") ?? "";
      const list = n.getElementsByTagNameNS(W, "numPr").length > 0;
      const t = textOf(n).trim();
      if (!t) continue;
      const h = style.match(/^(?:Heading|Titre|berschrift)?\s*(\d)$/i) ?? style.match(/heading\s*(\d)/i);
      if (/^title$/i.test(style)) out.push(`# ${t.replace(/\*\*/g, "")}`);
      else if (h) out.push(`${"#".repeat(Math.min(6, Number(h[1]) + 1))} ${t.replace(/\*\*/g, "")}`);
      else if (list) out.push(`- ${t}`);
      else out.push(t);
    } else if (n.localName === "tbl") {
      const rows = kids(n, "tr").map((tr: any) => kids(tr, "tc").map((tc: any) => kids(tc, "p").map(textOf).join(" ")));
      out.push(table(rows));
    }
  }
  return out.join("\n\n");
}

const cellText = (v: ExcelJS.CellValue): string => {
  if (v == null) return "";
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === "object") {
    if ("result" in v) return cellText(v.result as ExcelJS.CellValue);
    if ("richText" in v) return v.richText.map((t) => t.text).join("");
    if ("text" in v) return String(v.text);
    if ("error" in v) return String(v.error);
  }
  return String(v);
};

/** Rows of every sheet of a workbook (or a CSV file). */
export async function sheetsOf(name: string, data: Uint8Array): Promise<{ name: string; rows: string[][] }[]> {
  const book = new ExcelJS.Workbook();
  if (/\.(csv|tsv)$/i.test(name)) {
    const text = new TextDecoder().decode(data).replace(/^﻿/, "");
    const first = text.split(/\r?\n/, 1)[0] ?? "";
    const sep = /\.tsv$/i.test(name) ? "\t" : [";", ",", "\t"].sort((a, b) => first.split(b).length - first.split(a).length)[0];
    return [{ name: name.replace(/\.\w+$/, ""), rows: parseCsv(text, sep).filter((r) => r.some((c) => c !== "")) }];
  }
  await book.xlsx.load(Buffer.from(data) as unknown as ArrayBuffer);
  return book.worksheets.map((s) => {
    const rows: string[][] = [];
    s.eachRow({ includeEmpty: false }, (row) => rows.push(Array.from({ length: s.actualColumnCount }, (_, i) => cellText(row.getCell(i + 1).value))));
    return { name: s.name, rows };
  });
}

async function pptx(data: Uint8Array) {
  const deck = await Pptx.load(data);
  const slides = await deck.structure();
  return slides
    .map((s) => {
      const texts = s.shapes.filter((x) => x.text || x.rows).map((x) => (x.rows ? table(x.rows) : x.text!));
      return `## Slide ${s.number}\n\n${texts.join("\n\n")}${s.notes ? `\n\nNotes: ${s.notes}` : ""}`;
    })
    .join("\n\n");
}

const html = (s: string) =>
  s
    .replace(/<(script|style)[\s\S]*?<\/\1>/gi, "")
    .replace(/<h([1-6])[^>]*>([\s\S]*?)<\/h\1>/gi, (_m, n, t) => `\n${"#".repeat(Number(n))} ${t}\n`)
    .replace(/<li[^>]*>/gi, "\n- ")
    .replace(/<(br|\/p|\/div|\/tr)[^>]*>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/\n{3,}/g, "\n\n")
    .trim();

/** A document as markdown (by its file name's extension). */
export async function toMarkdown(name: string, data: Uint8Array): Promise<string> {
  const ext = name.split(".").pop()!.toLowerCase();
  if (ext === "pdf") return pdf(data);
  if (ext === "docx") return docx(data);
  if (ext === "pptx") return pptx(data);
  if (["xlsx", "xlsm", "csv", "tsv"].includes(ext)) return (await sheetsOf(name, data)).map((s) => `## ${s.name}\n\n${table(s.rows)}`).join("\n\n");
  const text = new TextDecoder().decode(data);
  if (ext === "html" || ext === "htm") return html(text);
  if (ext === "json") return `\`\`\`json\n${text}\n\`\`\``;
  return text;
}

/** CSV text as rows: quoted fields (with separators, doubled quotes and line breaks inside) are kept whole. */
export function parseCsv(text: string, sep: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  const src = text.replace(/^\uFEFF/, "");
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (quoted) {
      if (c === '"') { if (src[i + 1] === '"') (field += '"', i++); else quoted = false; }
      else field += c;
    } else if (c === '"' && field === "") quoted = true;
    else if (c === sep) (row.push(field), (field = ""));
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && src[i + 1] === "\n") i++;
      row.push(field); field = "";
      if (row.some((v) => v !== "")) rows.push(row);
      row = [];
    } else field += c;
  }
  row.push(field);
  if (row.some((v) => v !== "")) rows.push(row);
  return rows;
}
