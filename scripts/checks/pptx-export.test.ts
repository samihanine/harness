import { gunzipSync, gzipSync } from "node:zlib";
import { afterAll, expect, mock, test } from "bun:test";
import JSZip from "jszip";
import type { Template } from "@shared/slides";

let fail = false;
let zones: Record<string, unknown> = {};
let noConfig = false;
const config = Buffer.from(JSON.stringify({ clusterUrl: "https://cluster.example" })).toString("base64");
/** A picture of a real size (4 × 2): what is cut or fitted depends on it. */
const wide = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGOYmWYMRwzIHAB/mgmR9wXD9AAAAABJRU5ErkJggg==", "base64");
const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/l9sAAAAASUVORK5CYII=", "base64");
mock.module("../../server/capture/browser", () => ({
  captureReport: async () => { if (fail) throw new Error("Report inaccessible"); return { png }; },
  capturePage: async () => { if (fail) throw new Error("Report inaccessible"); return { png, size: { w: 1280, h: 720 } }; },
  cropPicture: async () => png,
  viewState: async () => "H4sIAAAA",
  rasterize: async () => png, renderHtml: async () => png, renderPdfOf: async () => png,
}));
mock.module("../../server/pbi/resolve", () => ({ resolveReport: async (ref: { id: string }) => ({ ...ref, embedUrl: noConfig ? undefined : `https://app.powerbi.com/reportEmbed?reportId=${ref.id}&config=${config}` }) }));
mock.module("../../server/slides/zones", () => ({ zonesOf: async () => zones, visualPlacesOf: async () => ({}) }));
process.env.HUB_DB = ":memory:";
const { deckPptx } = await import("../../server/slides/render");
afterAll(() => mock.restore());
const layout: Template = { id: "test", name: "Test", elements: [
  { type: "text", slot: "title", x: 1, y: 1, w: 6, h: 1 },
  { type: "powerbi", slot: "powerbi", x: 1, y: 2, w: 8, h: 4 },
] };
const link = (id: string) => `https://app.powerbi.com/groups/me/reports/${id}/page`;

test("PowerPoint keeps text editable and embeds the report image", async () => {
  const zip = await JSZip.loadAsync(await deckPptx(`template: test\npowerbi: ${link("11111111-1111-1111-1111-111111111111")}\n\n# Editable title`, [layout]));
  const xml = await zip.file("ppt/slides/slide1.xml")!.async("string");
  expect(xml).toContain("<a:t>Editable title</a:t>");
  expect(xml).toContain("<p:pic>");
  expect(Object.keys(zip.files).some((name) => name.startsWith("ppt/media/"))).toBe(true);
});

test("A Power BI page is live: the add-in over its picture, every part related and typed", async () => {
  const url = link("11111111-1111-1111-1111-111111111111");
  const zip = await JSZip.loadAsync(await deckPptx(`template: test\npowerbi: ${url}\n\n# Live`, [layout]));
  const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const rels = await zip.file("ppt/slides/_rels/slide1.xml.rels")!.async("string");
  const ext = await zip.file("ppt/webextensions/webextension1.xml")!.async("string");
  const used = slide.match(/<we:webextensionref r:id="([^"]+)"/)![1];
  expect(rels).toContain(`Id="${used}"`);
  expect(slide).toMatch(/<mc:Fallback><p:pic>/);
  expect(ext).toContain("wa200003233");
  expect(ext).toContain("11111111-1111-1111-1111-111111111111/page");
  expect(ext).toContain('name="isFooterCollapsed" value="true"');
  const image = (await zip.file("ppt/webextensions/_rels/webextension1.xml.rels")!.async("string")).match(/Target="\.\.\/([^"]+)"/)![1];
  expect(zip.file(`ppt/${image}`)).toBeTruthy();
  expect(await zip.file("[Content_Types].xml")!.async("string")).toContain("/ppt/webextensions/webextension1.xml");
});

test("A part of a page is one add-in per visual inside it, at its place", async () => {
  const { liveViews } = await import("../../server/slides/live");
  const { db } = await import("../../server/db");
  const id = "33333333-3333-3333-3333-333333333333";
  db.run(`INSERT INTO report (id, name, pbi_id, kind) VALUES (900, 'R', '${id}', 'library')`);
  db.run("INSERT INTO page (id, report_id, name, display_name, width, height) VALUES (900, 900, 'page', 'Page', 1000, 500)");
  db.run("INSERT INTO visual (report_id, page_id, name, type, x, y, width, height) VALUES (900,900,'a','card',0,0,200,100),(900,900,'b','lineChart',200,0,300,250),(900,900,'t','textbox',0,100,200,50),(900,900,'far','card',800,0,200,100)");
  const views = await liveViews(link(id), { x: 0, y: 0, w: 0.5, h: 0.5 });
  expect(views.map((v) => v.properties.visualName)).toEqual(["a", "b"]);
  expect(views[1].at).toEqual({ x: 0.4, y: 0, w: 0.6, h: 1 });
  expect((await liveViews(link(id)))[0].properties.visualName).toBeUndefined();
});

test("Pictures only, when asked", async () => {
  const zip = await JSZip.loadAsync(await deckPptx(`template: test\npowerbi: ${link("11111111-1111-1111-1111-111111111111")}\n\n# P`, [layout], "P", { live: false }));
  expect(Object.keys(zip.files).some((n) => n.includes("webextension"))).toBe(false);
});

test("PowerPoint export fails explicitly when the Power BI image cannot be captured", async () => {
  fail = true;
  await expect(deckPptx(`template: test\npowerbi: ${link("22222222-2222-2222-2222-222222222222")}\n\n# Title`, [layout])).rejects.toThrow("Report inaccessible");
});

test("The add-in's embed address holds a config that reads as JSON; without one the view is a picture", async () => {
  fail = false;
  const { liveViews } = await import("../../server/slides/live");
  const url = link("11111111-1111-1111-1111-111111111111");
  const embed = String((await liveViews(url))[0].properties.embedUrl);
  expect(JSON.parse(Buffer.from(new URL(embed, "https://x.y").searchParams.get("config")!, "base64").toString()).clusterUrl).toBe("https://cluster.example");
  noConfig = true;
  expect(await liveViews(url)).toEqual([]);
  noConfig = false;
});

const pptxOf = async (markdown: string, t: Template) => (await JSZip.loadAsync(await deckPptx(markdown, [t], "T", { live: false }))).file("ppt/slides/slide1.xml")!.async("string");

test("A photo is cut to its box, not stretched", async () => {
  // 2:1 in a square: a quarter cut on each side.
  const { mkdtemp, writeFile } = await import("node:fs/promises");
  const { createProject } = await import("../../server/projects");
  const { asUser } = await import("../../server/db");
  const { userOf } = await import("../../server/ms/auth");
  const dir = await mkdtemp("/tmp/deck-");
  await writeFile(`${dir}/wide.png`, wide);
  const xml = await asUser(userOf("deck@local"), async () => {
    const p = await createProject({ path: dir });
    return pptxOf("template: photo\n\n# T", { id: "photo", name: "P", elements: [{ type: "image", src: `project:${p.id}/wide.png`, x: 0, y: 0, w: 4, h: 4 }] });
  });
  const cut = xml.match(/<a:srcRect ([^>]*)\/>/)![1];
  expect(cut).toContain('l="25000"');
  expect(cut).toContain('r="25000"');
});

test("A bullet with a bold word keeps its bullet: one paragraph setting per paragraph", async () => {
  const xml = await pptxOf("template: body\n\n# T\n\n- Day: **weekday** comparison\n- Next", { id: "body", name: "B", elements: [{ type: "text", slot: "body", x: 1, y: 1, w: 8, h: 3, style: { size: 14 } }] });
  const paragraphs = xml.match(/<a:p>[\s\S]*?<\/a:p>/g)!.filter((p) => p.includes("<a:t>"));
  expect(paragraphs.length).toBe(2);
  for (const p of paragraphs) (expect(p.match(/<a:pPr/g)?.length).toBe(1), expect(p).toContain("buChar"));
});

const REPORT = "44444444-4444-4444-4444-444444444444";
const guide: Template = { id: "guide", name: "Guide", elements: [
  { type: "shape", x: 4, y: 1, w: 9, h: 6, fill: "#EEEEEE" },
  { type: "text", slot: "title", x: 0.3, y: 0.2, w: 6, h: 0.6 },
  { type: "items", x: 0.3, y: 1, w: 3.5, h: 5, direction: "stack", item: [{ type: "text", slot: "rich", x: 0, y: 0, w: 0, h: 0, style: { size: 11 } }] },
  { type: "view", x: 4.5, y: 1.5, w: 8, h: 5 },
] };

test("A part of a page is the live page itself: the part on its box, the rest masked, the slide over it", async () => {
  const page = link(REPORT);
  const size = { w: 1600, h: 1200 };
  zones = { [page]: { page: size }, [`${page}/a`]: { page: size, box: { x: 0.5, y: 0.5, w: 0.25, h: 0.25 } }, [`${page}/s`]: { page: size, box: { x: 0.5, y: 0.4, w: 0.1, h: 0.05 } } };
  const zip = await JSZip.loadAsync(await deckPptx(`template: guide\n\n# T\n${page}\n\n### Chart\n@visual: a\nText\n\n### Slicer\n@visual: s\nText\n\n---\ntemplate: guide\n\n# T2\n${page}\n\n### Chart\n@visual: a\nText`, [guide], "T", { mode: "zone" }));
  zones = {};
  const xml = await zip.file("ppt/slides/slide1.xml")!.async("string");
  // One add-in, a page (no visual), first on the slide: masks, panel, frames and texts are over it.
  expect(Object.keys(zip.files).filter((n) => /webextension\d+\.xml$/.test(n)).length).toBe(2);
  expect(await zip.file("ppt/webextensions/webextension1.xml")!.async("string")).not.toContain('name="visualName"');
  expect(xml.indexOf("<p:graphicFrame>")).toBeLessThan(xml.indexOf("Report mask 1"));
  expect(xml.lastIndexOf("Report mask")).toBeLessThan(xml.indexOf("<a:t>T</a:t>"));
  // The same page on two slides: its picture once in the file.
  expect(Object.keys(zip.files).filter((n) => /^ppt\/media\/.*png$/.test(n)).length).toBe(1);
  // The frame of the chart is where the enlarged page puts it.
  const nums = (s: string) => [...s.matchAll(/(?:x|y|cx|cy)="(-?\d+)"/g)].map((m) => Number(m[1]) / 914400);
  const [px, py] = nums(xml.match(/<p:graphicFrame>[\s\S]*?<p:xfrm>([\s\S]*?)<\/p:xfrm>/)![1]);
  const [, , pw, ph] = nums(xml.match(/<mc:Fallback>[\s\S]*?<a:xfrm[^>]*>([\s\S]*?)<\/a:xfrm>/)![1]);
  const frames = [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map((m) => m[0]).filter((x) => /<a:ln w="25400"/.test(x)).map((x) => nums(x.match(/<a:xfrm[^>]*>([\s\S]*?)<\/a:xfrm>/)![1]));
  const chart = frames.find((f) => Math.abs(f[2] / pw - 0.25) < 0.01)!;
  expect(chart[0]).toBeCloseTo(px + 0.5 * pw, 1);
  expect(chart[1]).toBeCloseTo(py + 0.5 * ph, 1);
});

test("A report state is given back with its Filters pane hidden; one that cannot be read is left out", async () => {
  const { withoutFilterPane } = await import("../../server/slides/live");
  const state = gzipSync(Buffer.from(JSON.stringify({ explorationState: { activeSection: "p", sections: { p: {} } } }))).toString("base64");
  const j = JSON.parse(gunzipSync(Buffer.from(withoutFilterPane(state)!, "base64")).toString());
  expect(j.explorationState.activeSection).toBe("p");
  expect(j.explorationState.objects.merge.outspacePane[0].properties.visible.expr.Literal.Value).toBe("false");
  expect(withoutFilterPane("H4sIAAAA")).toBeUndefined();
});

test("The test PowerPoint: each way of showing a report live, on a report of the Library", async () => {
  const { db } = await import("../../server/db");
  const { liveTest } = await import("../../server/slides/live-test");
  const id = "55555555-5555-5555-5555-555555555555";
  db.run(`INSERT INTO report (id, name, pbi_id, kind) VALUES (950, 'Sample', '${id}', 'library')`);
  db.run("INSERT INTO page (id, report_id, name, display_name, width, height) VALUES (950, 950, 'page', 'Page', 1280, 720)");
  db.run("INSERT INTO visual (report_id, page_id, name, type, x, y, width, height) VALUES (950,950,'c','lineChart',300,200,600,400),(950,950,'s','slicer',10,10,200,60)");
  zones = Object.fromEntries([["c", { x: 0.23, y: 0.28, w: 0.47, h: 0.55 }], ["s", { x: 0.01, y: 0.01, w: 0.15, h: 0.08 }]].map(([v, box]) => [`${link(id)}/${v}`, { page: { w: 1280, h: 720 }, box }]));
  const zip = await JSZip.loadAsync(await liveTest(950));
  zones = {};
  expect(Object.keys(zip.files).filter((n) => /slides\/slide\d+\.xml$/.test(n)).length).toBe(6);
  expect(Object.keys(zip.files).filter((n) => /webextension\d+\.xml$/.test(n)).length).toBe(5);
  if (process.env.LIVE_TEST) await Bun.write(process.env.LIVE_TEST, await zip.generateAsync({ type: "nodebuffer" }));
});

test("The built-in layout that explains a report draws its part, frames and numbers", async () => {
  const { DEFAULT_TEMPLATES } = await import("@shared/slide-templates");
  const { parseSlides, resolveSlide, viewProblems } = await import("@shared/slides");
  const t = DEFAULT_TEMPLATES.find((x) => x.id === "explain")!;
  const page = link(REPORT);
  const places = { [page]: { page: { w: 1280, h: 720 } }, [`${page}/a`]: { page: { w: 1280, h: 720 }, box: { x: 0.1, y: 0.1, w: 0.5, h: 0.5 } } };
  const c = parseSlides(`template: explain\n\n# T\n## S\n${page}\n\n### A\n@visual: a\n@tone: green\nText`)[0];
  expect(viewProblems(t, c, places)).toEqual([]);
  const drawn = resolveSlide(t, c, places);
  expect(drawn.some((d) => d.type === "powerbi" && d.region)).toBe(true);
  expect(drawn.filter((d) => d.type === "shape" && d.over).length).toBe(2);
});
