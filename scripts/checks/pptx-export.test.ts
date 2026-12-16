import { afterAll, expect, mock, test } from "bun:test";
import JSZip from "jszip";
import type { Template } from "@shared/slides";

let fail = false;
const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/l9sAAAAASUVORK5CYII=", "base64");
mock.module("../../server/capture/browser", () => ({
  captureReport: async () => { if (fail) throw new Error("Report inaccessible"); return { png }; },
  capturePage: async () => { if (fail) throw new Error("Report inaccessible"); return { png, size: { w: 1280, h: 720 } }; },
  cropPicture: async () => png,
  rasterize: async () => png, renderHtml: async () => png, renderPdfOf: async () => png,
}));
mock.module("../../server/pbi/resolve", () => ({ resolveReport: async (ref: { id: string }) => ref }));
mock.module("../../server/slides/zones", () => ({ zonesOf: async () => ({}) }));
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

test("PowerPoint export fails explicitly when the Power BI image cannot be captured", async () => {
  fail = true;
  await expect(deckPptx(`template: test\npowerbi: ${link("22222222-2222-2222-2222-222222222222")}\n\n# Title`, [layout])).rejects.toThrow("Report inaccessible");
});
