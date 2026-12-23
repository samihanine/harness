/** What makes a layout serve any report: texts and lists that fit, marks drawn around the visuals named. */
import { expect, test } from "bun:test";
import { GOLD, GREEN, parseSlides, resolveSlide, viewProblems, type Drawn, type Template } from "@shared/slides";
import { matchPlaces, onPage } from "../../server/slides/places";

const PAGE = "https://app.powerbi.com/groups/me/reports/11111111-1111-1111-1111-111111111111/page";
const legend: Template = {
  id: "legend",
  name: "Legend",
  elements: [
    { type: "items", x: 0, y: 1, w: 3.5, h: 5, direction: "stack", gap: 0.1, grow: 1.3, spread: 0.3, max: 20, item: [{ type: "text", slot: "num", x: 0, y: 0, w: 0.3, h: 0.3, style: { size: 12 } }, { type: "text", slot: "rich", x: 0.4, y: 0, w: 0, h: 0, style: { size: 11 } }] },
    { type: "view", x: 4, y: 1, w: 9, h: 6 },
  ],
};
const items = (n: number, text: string) => Array.from({ length: n }, (_, i) => `### Point ${i + 1}\n${text}`).join("\n\n");
const texts = (md: string) => resolveSlide(legend, parseSlides(`template: legend\n\n# T\n\n${md}`)[0]).filter((d): d is Extract<Drawn, { type: "text" }> => d.type === "text" && d.rich);

test("A legend's text is bigger when short, smaller when long, and stays in its box", () => {
  const few = texts(items(2, "A few words."));
  const many = texts(items(12, "A longer explanation of what this visual shows, with the figures it holds and how to read them."));
  expect(few[0].style.size!).toBeGreaterThan(11);
  expect(many[0].style.size!).toBeLessThan(11);
  expect(Math.max(...many.map((t) => t.y + t.h))).toBeLessThanOrEqual(6.01);
  many.slice(1).forEach((t, i) => expect(t.y).toBeGreaterThanOrEqual(many[i].y + many[i].h - 0.01));
});

test("Marks are drawn around the visuals an item names, their numbers apart", () => {
  const c = parseSlides(`template: legend\n\n# T\n${PAGE}\n\n### Chart\n@visual: a, b\nText\n\n### Selector\n@visual: s\n@tone: green\nText\n\n### Remark\n@kind: warning\nText`)[0];
  const box = (x: number, y: number, w: number, h: number) => ({ page: { w: 1000, h: 1000 }, box: { x, y, w, h } });
  const zones = { [PAGE]: { page: { w: 1000, h: 1000 } }, [`${PAGE}/a`]: box(0.1, 0.1, 0.3, 0.2), [`${PAGE}/b`]: box(0.5, 0.1, 0.3, 0.2), [`${PAGE}/s`]: box(0.1, 0.1, 0.1, 0.05) };
  const out = resolveSlide(legend, c, zones);
  const frames = out.filter((d): d is Extract<Drawn, { type: "shape" }> => d.type === "shape" && !!d.over && d.shape === "rect");
  const dots = out.filter((d): d is Extract<Drawn, { type: "shape" }> => d.type === "shape" && !!d.over && d.shape === "ellipse");
  expect(frames.map((f) => f.line?.color)).toEqual([GOLD, GREEN]);
  // From the left of a to the right of b.
  expect(frames[0].w / frames[1].w).toBeCloseTo(7, 1);
  expect(Math.hypot(dots[0].x - dots[1].x, dots[0].y - dots[1].y)).toBeGreaterThan(0.3);
});

test("A link in a field or a sentence stays a link; alone on its line it is a view", () => {
  const c = parseSlides(`# T\n${PAGE}\n\n### Card\n@link: [Click here](${PAGE})\nText`)[0];
  expect(c.powerbi).toEqual([PAGE]);
  expect(c.items[0].fields.link).toBe(`[Click here](${PAGE})`);
});

test("Grouped visuals are placed on the page, two alike in two groups apart", () => {
  const all = [{ name: "g", x: 100, y: 200, group_name: null }, { name: "v", x: 5, y: 6, group_name: "g" }];
  expect(onPage(all[1], all)).toEqual({ x: 105, y: 206 });
  const same = { x: 0, y: 0, w: 50, h: 20 };
  const drawn = [{ x: 10, y: 10, w: 50, h: 20, hx: 10, hy: 10 }, { x: 10, y: 300, w: 50, h: 20, hx: 10, hy: 300 }];
  expect(matchPlaces([{ name: "one", ...same }, { name: "two", ...same }], drawn)).toEqual({ moved: { one: { x: 10, y: 10 }, two: { x: 10, y: 300 } }, missing: 0 });
});

test("A report explained badly is refused: too large to be read, not on the page, placed or framed by hand", () => {
  const size = { w: 1920, h: 1080 };
  const zones = { [PAGE]: { page: size }, [`${PAGE}/wide`]: { page: size, box: { x: 0, y: 0.1, w: 1, h: 0.2 } }, [`${PAGE}/left`]: { page: size, box: { x: 0, y: 0.1, w: 0.4, h: 0.4 } } };
  const problems = (md: string) => viewProblems(legend, parseSlides(`template: legend\n\n# T\n${md}`)[0], zones).join(" | ");
  expect(problems(`${PAGE}\n\n### A\n@visual: left\nText`)).toBe("");
  expect(problems(`${PAGE}\n\n### A\n@visual: wide\nText`)).toMatch(/45 % of its size.*1440 × 960 px at most/);
  expect(problems(`${PAGE}\n\n### A\n@visual: left, nope\nText`)).toMatch(/not on this report page: nope/);
  expect(problems(`@view 5,1,3,2 ${PAGE}/left\n\n### A\n@num: 1\nText`)).toMatch(/placed with @view/);
  expect(problems(`${PAGE}\n![](marks.svg)\n\n### A\n@visual: left\nText`)).toMatch(/SVG/);
});

test("The part shown and a frame may be given in page pixels; neighbours' frames keep apart", () => {
  const size = { w: 1000, h: 500 };
  const zones = { [PAGE]: { page: size } };
  const out = resolveSlide(legend, parseSlides(`template: legend\ncrop: 0,0,500,250\n\n# T\n${PAGE}\n\n### A\n@zone: 100,50,100,100\nText\n\n### B\n@zone: 200,50,100,100\nText`)[0], zones);
  const view = out.find((d) => d.type === "powerbi") as Extract<Drawn, { type: "powerbi" }>;
  expect(view.region).toEqual({ x: 0, y: 0, w: 0.5, h: 0.5 });
  const [a, b] = out.filter((d): d is Extract<Drawn, { type: "shape" }> => d.type === "shape" && !!d.over && d.shape === "rect");
  expect(a.x).toBeCloseTo(view.x + view.w * 0.2, 3);
  expect(b.x - a.x - a.w).toBeCloseTo(4 / 96, 3);
});
