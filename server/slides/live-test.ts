/**
 * A PowerPoint that tells how this computer's PowerPoint shows Power BI's add-in: the same report page live in each way
 * the presentations can use it (server/slides/live.ts), with frames where it should fall. Only opening it can tell what
 * the add-in keeps for itself around a page, and whether masks and frames stay over it in a slide show.
 */
import PptxGenJS from "pptxgenjs";
import { SLIDE, type Box } from "@shared/slides";
import { viewState } from "../capture/browser";
import { row, rows } from "../db";
import { reportUrl } from "@shared/links";
import { resolveReport } from "../pbi/resolve";
import { liveName, livePage, liveViews, withLive, withoutFilterPane, type LiveView } from "./live";
import { addZone, pagePicture, powerbiPicture } from "./render";
import { zonesOf } from "./zones";

type Visual = { name: string; type: string; title: string | null; width: number; height: number };
const FLAT = /shape|textbox|image|actionButton|group|Navigator/i;

/** The test on one page of a Library report (the first one by default). */
export async function liveTest(reportId: number, pageId?: number): Promise<Buffer> {
  const report = row<{ id: number; name: string; pbi_id: string | null }>("SELECT id, name, pbi_id FROM report WHERE id = ?", reportId);
  if (!report?.pbi_id) throw Object.assign(new Error("This report is not in Power BI."), { status: 400 });
  const page = row<{ id: number; name: string; display_name: string; width: number; height: number }>(`SELECT id, name, display_name, width, height FROM page WHERE report_id = ? ${pageId ? "AND id = ?" : ""} ORDER BY position LIMIT 1`, reportId, ...(pageId ? [pageId] : []));
  if (!page) throw Object.assign(new Error("This report has no page in the Library: refresh it."), { status: 400 });
  const ref = await resolveReport({ id: report.pbi_id });
  const url = `${reportUrl(ref)}/${page.name}`;
  const visuals = rows<Visual>("SELECT name, type, title, width, height FROM visual WHERE page_id = ? AND hidden = 0", page.id).filter((v) => !FLAT.test(v.type) && v.width > 40 && v.height > 20);
  const slicer = visuals.find((v) => /slicer/i.test(v.type));
  const chart = visuals.filter((v) => !/slicer|card/i.test(v.type)).sort((a, b) => b.width * b.height - a.width * a.height)[0] ?? visuals[0];
  const [live, png] = [await livePage(url), await pagePicture(url)];
  if (!live) throw new Error("This report cannot be live in PowerPoint: Power BI gives no address for it.");
  const zones = await zonesOf([chart, slicer].flatMap((v) => (v ? [`${url}/${v.name}`] : [])));
  const placeOf = (v?: Visual) => v && zones[`${url}/${v.name}`]?.box;

  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "WIDE", width: SLIDE.w, height: SLIDE.h });
  pptx.layout = "WIDE";
  const addins: LiveView[] = [];
  let n = 0;
  const slide = (title: string, look: string) => {
    const s = pptx.addSlide();
    return { s, label: () => s.addText([{ text: `Test ${++n} · ${title}`, options: { bold: true, breakLine: true } }, { text: look, options: { color: "555555", fontSize: 11 } }], { x: 0.3, y: 0.15, w: 12.7, h: 0.75, fontSize: 15, fontFace: "Arial", margin: 0, valign: "top" }) };
  };
  type S = ReturnType<typeof slide>["s"];
  const frame = (s: S, b: Box, color = "E3000F") => s.addShape("rect", { ...b, fill: { type: "none" } as never, line: { color, width: 2 } });
  const mark = (s: S, b: Box, t: string) => (frame(s, b, "A57C37"), s.addText(t, { shape: "ellipse", x: b.x - 0.17, y: b.y - 0.17, w: 0.34, h: 0.34, fill: { color: "A57C37" }, color: "FFFFFF", align: "center", valign: "middle", fontSize: 12, margin: 0 }));

  const intro = pptx.addSlide();
  intro.addText(
    [
      "Power BI live in PowerPoint: a test",
      "1. Open this file in PowerPoint (desktop), signed in to Power BI, and let each slide load.",
      "2. Take a picture of each slide in normal view, then of each slide in slide show (F5).",
      "3. Wait two or three minutes on test 2: does the \"Refresh\" message appear, and where?",
      "4. Send the pictures back: they say where the red and gold frames fall, and whether the white masks stay over the report.",
    ].map((text, i) => ({ text, options: { breakLine: true, bold: !i, fontSize: i ? 15 : 24, paraSpaceAfter: 10 } })),
    { x: 0.8, y: 1, w: 11.7, h: 4.5, fontFace: "Arial", valign: "top" },
  );

  const fit = (box: Box, w: number, h: number): Box => {
    const k = Math.min(box.w / w, box.h / h);
    return { x: box.x + (box.w - w * k) / 2, y: box.y, w: w * k, h: h * k };
  };
  const whole = slide("the whole page", "The page should fill the red frame exactly, the Filters pane and the bottom bar outside it.");
  const wholeBox = fit({ x: 0.5, y: 1, w: 12, h: 5.9 }, page.width, page.height);
  addZone(whole.s, addins, { view: live, png, box: wholeBox, masks: false });
  frame(whole.s, wholeBox);
  whole.label();

  // A part of the page around its largest visual, at 60 % at least, as an explained slide shows it.
  const at = placeOf(chart) ?? { x: 0, y: 0, w: 1, h: 1 };
  const pad = { x: 14 / page.width, y: 14 / page.height };
  const x = Math.max(0, at.x - pad.x), y = Math.max(0, at.y - pad.y);
  const region = { x, y, w: Math.min(1, at.x + at.w + pad.x) - x, h: Math.min(1, at.y + at.h + pad.y) - y };
  const box = fit({ x: 4.6, y: 1.15, w: 8.4, h: 5.9 }, region.w * page.width, region.h * page.height);
  const framed: Box = { x: box.x + ((at.x - region.x) / region.w) * box.w, y: box.y + ((at.y - region.y) / region.h) * box.h, w: (at.w / region.w) * box.w, h: (at.h / region.h) * box.h };
  const part = (view: LiveView, title: string) => {
    const p = slide(title, "Only one visual should show, in the gold frame; this text and the panel on the left must stay readable, in the slide show too.");
    addZone(p.s, addins, { view, png, box, region });
    p.s.addShape("rect", { x: 0.3, y: 1.15, w: 3.9, h: 5.9, fill: { color: "F7F3EA" }, line: { color: "D9D9D9", width: 1 } });
    p.s.addText("This panel lies over the live report. If the report shows here, masks do not work on this computer.", { x: 0.5, y: 1.4, w: 3.5, h: 1.6, fontSize: 14, fontFace: "Arial", valign: "top", margin: 0 });
    mark(p.s, framed, "1");
    p.label();
  };
  part(live, "a part of the page, under masks");
  const state = await viewState(ref, { page: page.name }).then(withoutFilterPane, () => undefined);
  if (state) part({ ...live, properties: { ...live.properties, bookmark: state, initialStateBookmark: state } }, "the same, Filters pane hidden by a report state");

  // One visual alone, at its size and smaller; a slicer alone.
  const alone = async (v: Visual, scale: number, title: string) => {
    const view = (await liveViews(`${url}/${v.name}`))[0];
    if (!view) return;
    const k = Math.min(scale, 12.3 / (v.width / SLIDE.dpi), 5.9 / (v.height / SLIDE.dpi));
    const b = { x: 0.5, y: 1.1, w: (v.width / SLIDE.dpi) * k, h: (v.height / SLIDE.dpi) * k };
    const p = slide(`${title} (${Math.round(k * 100)} %)`, "Is the visual whole, its texts at the right size? Where are the Filters pane and the bottom bar?");
    p.s.addImage({ data: `data:image/png;base64,${(await powerbiPicture(`${url}/${v.name}`)).toString("base64")}`, ...b, objectName: liveName(addins.length) });
    addins.push(view);
    frame(p.s, b);
    p.label();
  };
  if (chart) (await alone(chart, 1, "one visual alone, at its size"), await alone(chart, 0.6, "one visual alone, smaller"));
  if (slicer) await alone(slicer, 1, "a slicer alone");
  return withLive((await pptx.write({ outputType: "nodebuffer" })) as Buffer, addins);
}
