/**
 * What ExcelJS does not write back, taken from the file as it was before a change: charts and shapes, pivot tables with
 * their caches, slicers and timelines, sparklines, names that are formulas, connections, links to other workbooks, the
 * data model, macros. Their parts are copied from the original package into the written one (new names, absolute
 * links), and the cells they point at follow the rows, columns and sheets the change moved (server/workbook/refs.ts).
 * Pivot tables are refreshed by Excel when it opens the file; one whose source got new rows right under it takes them.
 */
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import type ExcelJS from "exceljs";
import { followAll, moveLine, movesOf, sheetNow, type Step } from "./refs";

type Rel = { id: string; type: string; target: string; external: boolean };
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS = { x14: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", x15: "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main", xm: "http://schemas.microsoft.com/office/excel/2006/main" };

const unescape = (s: string) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, "&");
const escape = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const attr = (tag: string, name: string) => {
  const m = tag.match(new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`));
  return m ? unescape(m[1] ?? m[2] ?? "") : undefined;
};
const setAttr = (tag: string, name: string, value: string) => (attr(tag, name) === undefined ? tag.replace(/(\/?)>$/, ` ${name}="${escape(value)}"$1>`) : tag.replace(new RegExp(`(\\s${name}\\s*=\\s*)(?:"[^"]*"|'[^']*')`), (_, a) => `${a}"${escape(value)}"`));
const relsPath = (part: string) => part.replace(/([^/]+)$/, "_rels/$1.rels");
const kindOf = (type: string) => type.split("/").at(-1)!;

function resolve(from: string, target: string) {
  if (target.startsWith("/")) return target.slice(1);
  const out = from.split("/").slice(0, -1);
  for (const p of target.split("/")) p === ".." ? out.pop() : p !== "." && out.push(p);
  return out.join("/");
}

async function relsOf(zip: JSZip, part: string): Promise<Rel[]> {
  const xml = (await zip.file(relsPath(part))?.async("string")) ?? "";
  return [...xml.matchAll(/<Relationship\s[^>]*>/g)].map(([t]) => ({ id: attr(t, "Id")!, type: attr(t, "Type")!, external: attr(t, "TargetMode") === "External", target: attr(t, "TargetMode") === "External" ? attr(t, "Target")! : resolve(part, attr(t, "Target")!) }));
}
/** A link as written: absolute, or relative to `from` (ExcelJS reads only those). */
const relTag = (r: Rel, from?: string) => `<Relationship Id="${escape(r.id)}" Type="${escape(r.type)}" Target="${escape(r.external ? r.target : from ? `${"../".repeat(from.split("/").length - 1)}${r.target}`.replace(/^\.\.\/\.\.\/xl\//, "../") : `/${r.target}`)}"${r.external ? ' TargetMode="External"' : ""}/>`;

type Sheet = { name: string; id: string; part: string };
async function sheetsOf(zip: JSZip) {
  const rels = await relsOf(zip, "xl/workbook.xml");
  const xml = await zip.file("xl/workbook.xml")!.async("string");
  const sheets = [...xml.matchAll(/<(?:\w+:)?sheet\s[^>]*>/g)].flatMap(([t]): Sheet[] => {
    const part = rels.find((r) => r.id === attr(t, "r:id"))?.target;
    return part ? [{ name: attr(t, "name")!, id: attr(t, "sheetId")!, part }] : [];
  });
  return { rels, xml, sheets };
}

/** The end of a sheet's XML (after its cells) as a document: small whatever the sheet's size. */
function tailOf(xml: string) {
  const root = xml.match(/<worksheet[^>]*>/)?.[0] ?? "<worksheet>";
  const end = xml.lastIndexOf("</sheetData>");
  const at = end >= 0 ? end + 12 : (xml.match(/<sheetData\s*\/>/)?.index ?? 0) + (xml.match(/<sheetData\s*\/>/)?.[0].length ?? 0);
  return new DOMParser({ onError: () => undefined }).parseFromString(`${root}${xml.slice(at)}`, "text/xml");
}
/** Elements of a worksheet that come after its drawing, in the order Excel wants. */
const AFTER_DRAWING = /<(?:legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\s/>]|<\/worksheet>/;
/** The extensions of a sheet taken as they were (the others are ExcelJS's). */
const EXT = { sparklines: "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}", slicers: "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}", tableSlicers: "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}", timelines: "{7E03D99C-DC04-49d9-9315-930204A7B6E9}", validations: "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" };
/** The workbook's parts taken as they were. */
const BOOK_PARTS = new Set(["pivotCacheDefinition", "slicerCache", "timelineCacheDefinition", "timelineCache", "connections", "externalLink", "externalLinkPath", "customXml", "powerPivotData", "vbaProject", "person"]);

/** A drawing ExcelJS cannot write back (charts, shapes, slicers), or cannot read (written by another program than Excel). */
const ownDrawing = (xml: string) => /graphicFrame|<(?:xdr:)?(?:sp|grpSp|cxnSp)[\s>]|AlternateContent/.test(xml) || !xml.includes("<xdr:wsDr");

/** The file as ExcelJS can read it: without the drawings it does not know (put back by keepParts). */
export async function readable(data: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  const gone = new Set<string>();
  for (const f of zip.file(/^xl\/drawings\/[^/]*\.xml$/)) if (ownDrawing(await f.async("string"))) gone.add(f.name);
  if (!gone.size) return data;
  for (const f of zip.file(/^xl\/worksheets\/_rels\/[^/]*\.rels$/)) {
    const part = f.name.replace("_rels/", "").replace(/\.rels$/, "");
    const rels = await relsOf(zip, part);
    const drawing = rels.find((r) => gone.has(r.target));
    if (!drawing) continue;
    zip.file(f.name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.filter((r) => r !== drawing).map((r) => relTag(r, part)).join("")}</Relationships>`);
    const sheet = zip.file(part);
    if (sheet) zip.file(part, (await sheet.async("string")).replace(/<drawing\s[^>]*?(?:\/>|>\s*<\/drawing>)/, ""));
  }
  for (const name of gone) (zip.remove(name), zip.remove(relsPath(name)));
  return zip.generateAsync({ type: "uint8array", compression: "STORE" });
}

/**
 * `written` (ExcelJS's file) with what `original` had and it lost. `steps`: the structural changes made in between;
 * `names`: the defined names the change set or removed itself.
 */
export async function keepParts(original: Uint8Array, written: Uint8Array, book: ExcelJS.Workbook, steps: Step[] = [], names: Set<string> = new Set()): Promise<{ data: Uint8Array; lost: string[] }> {
  const [from, to] = await Promise.all([JSZip.loadAsync(original), JSZip.loadAsync(written)]);
  const a = await sheetsOf(from), b = await sheetsOf(to);
  const lost = new Set<string>();
  const types = await from.file("[Content_Types].xml")!.async("string");
  let newTypes = await to.file("[Content_Types].xml")!.async("string");
  const typeOf = (part: string) => [...types.matchAll(/<Override\s[^>]*>/g)].map(([t]) => t).find((t) => attr(t, "PartName")?.toLowerCase() === `/${part}`.toLowerCase());
  const defaultOf = (ext: string) => [...types.matchAll(/<Default\s[^>]*>/g)].map(([t]) => t).find((t) => attr(t, "Extension")?.toLowerCase() === ext.toLowerCase());
  const addType = (tag: string) => void (newTypes = newTypes.replace("</Types>", `${tag}</Types>`));

  /* Styles pivot tables and table styles point at: the original's differential formats added after ExcelJS's own, its number formats found again by their code. */
  const oldStyles = (await from.file("xl/styles.xml")?.async("string")) ?? "";
  let styles = (await to.file("xl/styles.xml")?.async("string")) ?? "";
  let offset = 0;
  const useStyles = (() => {
    let done = false;
    return () => {
      if (done || !styles) return;
      done = true;
      const inner = oldStyles.match(/<dxfs[^>]*>([\s\S]*?)<\/dxfs>/)?.[1] ?? "";
      const count = (s: string) => (s.match(/<dxf[\s/>]/g) ?? []).length;
      const mine = styles.match(/<dxfs[^>]*>([\s\S]*?)<\/dxfs>/)?.[1] ?? "";
      offset = count(mine);
      const all = `<dxfs count="${offset + count(inner)}">${mine}${inner}</dxfs>`;
      if (inner) styles = /<dxfs/.test(styles) ? styles.replace(/<dxfs[^>]*\/>|<dxfs[^>]*>[\s\S]*?<\/dxfs>/, () => all) : styles.replace(/<tableStyles|<colors|<extLst|<\/styleSheet>/, (m) => `${all}${m}`);
      const custom = oldStyles.match(/<tableStyles[^>]*>[\s\S]*?<\/tableStyles>/)?.[0];
      if (custom) styles = styles.replace(/<tableStyles[^>]*\/>|<tableStyles[^>]*>[\s\S]*?<\/tableStyles>/, () => dxf(custom));
    };
  })();
  const dxf = (s: string) => s.replace(/(\s(?:dxfId|dataDxfId|headerRowDxfId|totalsRowDxfId)=")(\d+)"/g, (_, k, n) => `${k}${Number(n) + offset}"`);
  const formats = new Map<string, string>();
  const numFmt = (s: string) =>
    s.replace(/(\snumFmtId=")(\d+)"/g, (all, k: string, id: string) => {
      if (Number(id) < 164) return all;
      if (!formats.has(id)) {
        const code = [...oldStyles.matchAll(/<numFmt\s[^>]*>/g)].map(([t]) => t).find((t) => attr(t, "numFmtId") === id);
        const list = [...styles.matchAll(/<numFmt\s[^>]*>/g)].map(([t]) => t);
        const known = code && list.find((t) => attr(t, "formatCode") === attr(code, "formatCode"));
        let next = known ? attr(known, "numFmtId")! : "0";
        if (code && !known) {
          next = String(Math.max(163, ...list.map((t) => Number(attr(t, "numFmtId")))) + 1);
          const tag = setAttr(code, "numFmtId", next);
          styles = /<numFmts[^>]*>/.test(styles) ? styles.replace(/<numFmts[^>]*>/, () => `<numFmts count="${list.length + 1}">${tag}`) : styles.replace(/(<styleSheet[^>]*>)/, (m) => `${m}<numFmts count="1">${tag}</numFmts>`);
        }
        formats.set(id, next);
      }
      return `${k}${formats.get(id)}"`;
    });

  /* Copies a part with everything it links to. */
  const copied = new Map<string, string>();
  const sheetIds = new Map(a.sheets.map((s) => [s.id, b.sheets.find((x) => x.name === sheetNow(s.name, steps))?.id]));
  const formula = (text: string, sheet?: string) => escape(followAll(unescape(text), steps, sheet));

  function adapt(part: string, xml: string, sheet?: string): string {
    if (/\/charts\/|\/chartex/i.test(part)) {
      xml = xml.replace(/(<((?:\w+:)?)f(?:\s[^>]*)?>)([^<]*)(<\/\2f>)/g, (_, open, _p, f, close) => `${open}${formula(f)}${close}`);
      // A pivot chart names its table: [Book.xlsx]Sheet!PivotTable1.
      return xml.replace(/(<c:pivotSource>\s*<c:name>)([^<]*)(<\/c:name>)/, (_, open, name, close) => {
        const m = unescape(name).match(/^(\[[^\]]*\])(.*)!([^!]*)$/);
        return m ? `${open}${escape(`${m[1]}${sheetNow(m[2].replace(/^'|'$/g, ""), steps) ?? m[2]}!${m[3]}`)}${close}` : `${open}${name}${close}`;
      });
    }
    if (/\/drawings\/[^/]*\.xml$/i.test(part) && sheet) {
      const moves = movesOf(sheet, steps);
      xml = xml.replace(/(\stextlink=")([^"]*)"/g, (_, k, f) => `${k}${formula(f, sheet)}"`);
      if (!moves.length) return xml;
      return xml.replace(/<(xdr:)?(from|to)>[\s\S]*?<\/\1?\2>/g, (block, _p, side) =>
        block.replace(/<((?:xdr:)?)(col|row)>(\d+)<\//g, (_, p, k, n) => `<${p}${k}>${moveLine(Number(n) + 1, k, moves, side === "to") - 1}</`));
    }
    if (/\/pivotTables\//i.test(part)) return numFmt(dxf(xml.replace(/(<location\s[^>]*?ref=")([^"]*)"/, (_, k, ref) => `${k}${formula(ref, sheet)}"`)));
    if (/\/pivotCacheDefinition/i.test(part)) {
      xml = xml.replace(/<pivotCacheDefinition\s[^>]*>/, (t) => setAttr(t, "refreshOnLoad", "1"));
      return numFmt(xml.replace(/<worksheetSource\s[^>]*>/, (t) => {
        const on = attr(t, "sheet"), ref = attr(t, "ref");
        if (!on || !ref || attr(t, "r:id")) return t;
        const now = sheetNow(on, steps);
        const moved = followAll(ref, steps, on);
        if (!now || moved.includes("#REF!")) return t;
        return setAttr(setAttr(t, "sheet", now), "ref", grown(on, now, ref, moved));
      }));
    }
    if (/\/(slicerCaches|timelineCaches)\//i.test(part)) return xml.replace(/(\stabId=")(\d+)"/g, (_, k, id) => `${k}${sheetIds.get(id) ?? id}"`);
    return xml;
  }

  const cells = new Map<string, string>();
  /** A pivot table's source, longer when rows were written right under it (there was nothing there before). */
  function grown(was: string, now: string, ref: string, moved: string) {
    const m = moved.match(/^(\$?[A-Z]+\$?\d+:\$?)([A-Z]+)(\$?)(\d+)$/i);
    const before = Number(ref.match(/(\d+)$/)?.[1]);
    const ws = book.getWorksheet(now);
    if (!m || !before || !ws) return moved;
    const line = (cells.get(was) ?? "").match(new RegExp(`<row\\s[^>]*?r="${before + 1}"[^>]*?(?:/>|>([\\s\\S]*?)</row>)`))?.[1];
    if (line && /<(v|f|is)[\s>]/.test(line)) return moved;
    const left = moved.match(/^\$?([A-Z]+)/i)![1];
    let last = Number(m[4]);
    const filled = (r: number) => {
      const v = ws.getCell(`${left}${r}`).value;
      return v !== null && v !== undefined && v !== "";
    };
    while (last < 1_048_576 && filled(last + 1)) last++;
    return `${m[1]}${m[2]}${m[3]}${last}`;
  }

  async function copy(part: string, sheet?: string): Promise<string | undefined> {
    const known = copied.get(part);
    if (known) return known;
    const file = from.file(part);
    if (!file) return undefined;
    // A name of its own (ExcelJS numbers its parts again), kept from one change to the next.
    let target = part.replace(/(?:kept_)?([^/]+)$/, "kept_$1");
    for (let n = 2; to.file(target); n++) target = part.replace(/(?:kept_)?([^/]+)$/, `kept_${n}_$1`);
    copied.set(part, target);
    if (/\.(xml|vml)$/i.test(part)) to.file(target, adapt(part, await file.async("string"), sheet));
    else to.file(target, await file.async("uint8array"));
    const override = typeOf(part);
    if (override) addType(setAttr(override, "PartName", `/${target}`));
    else {
      const ext = part.split(".").at(-1)!;
      const known = defaultOf(ext);
      if (known && ![...newTypes.matchAll(/<Default\s[^>]*>/g)].some(([t]) => attr(t, "Extension")?.toLowerCase() === ext.toLowerCase())) newTypes = newTypes.replace(/(<Types[^>]*>)/, (m) => `${m}${known}`);
    }
    const rels = await relsOf(from, part);
    if (rels.length) {
      const out: string[] = [];
      for (const r of rels) {
        if (r.external) out.push(relTag(r));
        else {
          const t = await copy(r.target, sheet);
          if (t) out.push(relTag({ ...r, target: t }));
        }
      }
      to.file(relsPath(target), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${out.join("")}</Relationships>`);
    }
    return target;
  }
  const addRels = async (part: string, rels: Rel[]) => {
    if (!rels.length) return;
    const path = relsPath(part);
    const now = (await to.file(path)?.async("string")) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    const tags = rels.map((r) => relTag(r)).join("");
    to.file(path, /<Relationships[^>]*\/>/.test(now) ? now.replace(/<Relationships([^>]*)\/>/, (_, x) => `<Relationships${x}>${tags}</Relationships>`) : now.replace("</Relationships>", () => `${tags}</Relationships>`));
  };

  /* ---- Sheets ---- */
  const vba = a.rels.some((r) => kindOf(r.type) === "vbaProject");
  const usesPivot = a.rels.some((r) => kindOf(r.type) === "pivotCacheDefinition");
  if (usesPivot) useStyles();
  for (const s of a.sheets) cells.set(s.name, (await from.file(s.part)?.async("string")) ?? "");
  for (const s of a.sheets) {
    const now = b.sheets.find((x) => x.name === sheetNow(s.name, steps));
    if (!now) continue;
    const xml = cells.get(s.name)!;
    const rels = await relsOf(from, s.part);
    const added: Rel[] = [];
    const bring = async (r: Rel | undefined) => {
      const target = r && (await copy(r.target, s.name));
      if (!r || !target) return undefined;
      const id = `rIdKept${added.length + 1}`;
      added.push({ ...r, id, target });
      return id;
    };
    let out = await to.file(now.part)!.async("string");
    const drawing = rels.find((r) => kindOf(r.type) === "drawing");
    const drawn = drawing && (await from.file(drawing.target)?.async("string"));
    // A drawing of plain pictures only is ExcelJS's to write; one with charts, shapes or slicers is the original's.
    if (drawn && ownDrawing(drawn)) {
      const id = await bring(drawing);
      out = out.replace(/<drawing\s[^>]*\/>/, "");
      out = out.replace(AFTER_DRAWING, (m) => `<drawing xmlns:r="${REL}" r:id="${id}"/>${m}`);
    }
    for (const r of rels.filter((x) => kindOf(x.type) === "pivotTable")) {
      const ref = ((await from.file(r.target)?.async("string")) ?? "").match(/<location\s[^>]*?ref="([^"]*)"/)?.[1];
      // A pivot table whose cells were all removed is gone.
      if (ref && !followAll(ref, steps, s.name).includes("#REF!")) await bring(r);
    }
    const tail = tailOf(xml);
    const root = tail.documentElement;
    const exts: string[] = [];
    for (let n = root?.lastChild; n; n = n.previousSibling) {
      if (/^(?:controls|oleObjects)$/.test(n.nodeName) || (n.nodeName === "mc:AlternateContent" && /controls|oleObjects/.test(n.toString()))) lost.add(`form controls or embedded objects of "${now.name}"`);
      if (n.nodeName !== "extLst") continue;
      for (const e of [...n.childNodes].filter((x) => x.nodeName === "ext") as unknown as Element[]) {
        const uri = e.getAttribute("uri");
        if (!uri || !Object.values(EXT).some((u) => u.toLowerCase() === uri.toLowerCase()) || out.includes(uri)) continue;
        let text = new XMLSerializer().serializeToString(e as never);
        for (const [p, u] of Object.entries({ r: REL, ...NS })) if (new RegExp(`[<\\s/]${p}:`).test(text) && !text.includes(`xmlns:${p}=`)) text = text.replace("<ext", `<ext xmlns:${p}="${u}"`);
        text = text.replace(/(<xm:f>)([^<]*)(<\/xm:f>)/g, (_, o, f, c) => `${o}${formula(f, s.name)}${c}`).replace(/(<xm:sqref>)([^<]*)(<\/xm:sqref>)/g, (_, o, f, c) => `${o}${formula(f, s.name)}${c}`);
        if (/#REF!<\/xm:sqref>/.test(text)) continue;
        for (const id of new Set([...text.matchAll(/\sr:id="([^"]*)"/g)].map((m) => m[1]))) {
          const next = await bring(rels.find((r) => r.id === id));
          if (next) text = text.replaceAll(`r:id="${id}"`, `r:id="${next}"`);
        }
        exts.push(text);
      }
    }
    if (exts.length) out = /<extLst>[\s\S]*<\/extLst>\s*<\/worksheet>\s*$/.test(out) ? out.replace(/<\/extLst>\s*<\/worksheet>\s*$/, () => `${exts.join("")}</extLst></worksheet>`) : out.replace(/<\/worksheet>\s*$/, () => `<extLst>${exts.join("")}</extLst></worksheet>`);
    const code = vba ? xml.slice(0, 4000).match(/<sheetPr[^>]*\scodeName="([^"]*)"/)?.[1] : undefined;
    if (code) out = /<sheetPr/.test(out) ? out.replace(/<sheetPr/, `<sheetPr codeName="${code}"`) : out.replace(/(<worksheet[^>]*>)/, (m) => `${m}<sheetPr codeName="${code}"/>`);
    to.file(now.part, out);
    await addRels(now.part, added);
  }

  /* ---- Workbook ---- */
  let xml = b.xml;
  const added: Rel[] = [];
  const ids = new Map<string, string>();
  for (const r of a.rels.filter((x) => BOOK_PARTS.has(kindOf(x.type)))) {
    const target = r.external ? r.target : await copy(r.target);
    if (!target) continue;
    const id = `rIdKept${added.length + 1}`;
    ids.set(r.id, id);
    added.push({ ...r, id, target });
  }
  const element = (tag: string) => {
    const text = a.xml.match(new RegExp(`<${tag}[^>]*>[\\s\\S]*?</${tag}>`))?.[0];
    return text?.replace(/(\sr:id=")([^"]*)"/g, (_, k, id) => `${k}${ids.get(id) ?? id}"`);
  };
  const before = (next: RegExp, text: string) => void (xml = xml.replace(next, (m) => `${text}${m}`));
  const links = element("externalReferences");
  if (links && !xml.includes("<externalReferences")) before(/<definedNames|<calcPr|<\/workbook>/, links);
  const caches = element("pivotCaches");
  if (caches && !xml.includes("<pivotCaches")) before(/<extLst|<\/workbook>/, caches);
  // Slicers, timelines and the data model are announced in the workbook's extensions.
  const exts = [...(a.xml.match(/<extLst>([\s\S]*)<\/extLst>\s*<\/workbook>/)?.[1] ?? "").matchAll(/<ext\s[\s\S]*?<\/ext>/g)].map(([t]) => t).filter((t) => /slicerCaches|timelineCacheRefs|dataModel/.test(t));
  if (exts.length) {
    const text = exts.map((t) => {
      let e = t.replace(/(\sr:id=")([^"]*)"/g, (_, k, id) => `${k}${ids.get(id) ?? id}"`);
      for (const [p, u] of Object.entries({ r: REL, ...NS })) if (new RegExp(`[<\\s/]${p}:`).test(e) && !e.includes(`xmlns:${p}=`)) e = e.replace("<ext", `<ext xmlns:${p}="${u}"`);
      return e;
    }).join("");
    xml = xml.includes("<extLst>") ? xml.replace("</extLst>", () => `${text}</extLst>`) : xml.replace("</workbook>", () => `<extLst>${text}</extLst></workbook>`);
  }
  xml = withNames(xml, a, b, steps, names);
  if (vba) {
    newTypes = newTypes.replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
    const code = a.xml.match(/<workbookPr[^>]*\scodeName="([^"]*)"/)?.[1];
    if (code) xml = /<workbookPr/.test(xml) ? xml.replace(/<workbookPr/, `<workbookPr codeName="${code}"`) : xml;
  }
  to.file("xl/workbook.xml", xml);
  await addRels("xl/workbook.xml", added);
  if (styles) to.file("xl/styles.xml", styles);
  to.file("[Content_Types].xml", newTypes);
  return { data: await to.generateAsync({ type: "uint8array", compression: "DEFLATE" }), lost: [...lost] };
}

/** The defined names: the original's (formulas and constants too), followed, except those the change set itself; ExcelJS's own print areas and filters. */
function withNames(xml: string, a: Awaited<ReturnType<typeof sheetsOf>>, b: Awaited<ReturnType<typeof sheetsOf>>, steps: Step[], touched: Set<string>) {
  const read = (x: string) => [...x.matchAll(/<definedName(\s[^>]*)>([^<]*)<\/definedName>/g)].map((m) => ({ tag: `<definedName${m[1]}>`, name: attr(m[1], "name")!, sheet: attr(m[1], "localSheetId"), text: unescape(m[2]) }));
  const old = read(a.xml), now = read(xml);
  if (!old.length) return xml;
  const lower = new Set([...touched].map((n) => n.toLowerCase()));
  const kept = old.flatMap((n) => {
    if (n.name.startsWith("_xlnm.") && n.name !== "_xlnm.Print_Titles") return [];
    if (lower.has(n.name.toLowerCase())) return [];
    let tag = n.tag;
    let sheet: string | undefined;
    if (n.sheet !== undefined) {
      sheet = a.sheets[Number(n.sheet)]?.name;
      const at = sheet ? b.sheets.findIndex((s) => s.name === sheetNow(sheet!, steps)) : -1;
      if (at < 0) return [];
      tag = setAttr(tag, "localSheetId", String(at));
    }
    return [{ name: n.name, sheet: attr(tag, "localSheetId"), text: `${tag}${escape(followAll(n.text, steps, sheet))}</definedName>` }];
  });
  const replaced = new Set(old.filter((n) => !lower.has(n.name.toLowerCase())).map((n) => n.name.toLowerCase()));
  const own = now.filter((n) => (n.name.startsWith("_xlnm.") ? !(n.name === "_xlnm.Print_Titles" && kept.some((k) => k.name === n.name && k.sheet === n.sheet)) : !replaced.has(n.name.toLowerCase()))).map((n) => ({ name: n.name, text: `${n.tag}${escape(n.text)}</definedName>` }));
  const all = [...own, ...kept];
  const text = all.length ? `<definedNames>${all.map((n) => n.text).join("")}</definedNames>` : "";
  if (/<definedNames/.test(xml)) return xml.replace(/<definedNames[^>]*\/>|<definedNames[^>]*>[\s\S]*?<\/definedNames>/, () => text);
  return text ? xml.replace(/<calcPr|<pivotCaches|<extLst|<\/workbook>/, (m) => `${text}${m}`) : xml;
}
