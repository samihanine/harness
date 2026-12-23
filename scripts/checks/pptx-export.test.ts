import { afterAll, expect, mock, test } from "bun:test";
import JSZip from "jszip";
import type { Template } from "@shared/slides";

let fail = false;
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
mock.module("../../server/slides/zones", () => ({ zonesOf: async () => ({}), visualPlacesOf: async () => ({}) }));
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
