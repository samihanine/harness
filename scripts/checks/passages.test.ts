/** Documents are read by bounded pieces: passages and parts never exceed their size, search finds across accents. */
import { afterAll, expect, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-passages-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
const { cut, search, readPart, PASSAGE_CHARS, PART_CHARS, SEARCH_CHARS } = await import("../../server/library/passages");
const { row, run } = await import("../../server/db");
afterAll(() => rm(dir, { recursive: true, force: true }));

const sections = Array.from({ length: 40 }, (_, i) => `## Section ${i}\n\n${Array.from({ length: 6 }, (_, k) => `Paragraph ${k}. ${i === 27 ? "The Sell Out measure is net of returns (défilé excluded)." : "Lorem ipsum dolor sit amet ".repeat(12)}`).join("\n\n")}`).join("\n\n");
const table = `## Stock\n\n| a | b |\n|---|---|\n${Array.from({ length: 300 }, (_, i) => `| ${i} | value |`).join("\n")}`;
const md = `# Guide\n\n${sections}\n\n${table}`;

test("passages and parts stay within their size, headings kept", () => {
  const r = cut(1, md);
  expect(Math.max(...r.passages.map((p) => p.text.length))).toBeLessThanOrEqual(PASSAGE_CHARS);
  const perPart = new Map<number, number>();
  for (const p of r.passages) perPart.set(p.part, (perPart.get(p.part) ?? 0) + p.text.length);
  expect(Math.max(...perPart.values())).toBeLessThanOrEqual(PART_CHARS);
  expect(r.passages.map((p) => p.text).join("").length).toBeGreaterThan(md.length * 0.9);
  expect(r.passages.find((p) => p.text.includes("défilé"))!.headings).toEqual(["Guide", "Section 27"]);
  // The outline gives the part where a section starts.
  expect(r.outline.find((o) => o.heading.trim() === "Stock")!.part).toBe(r.passages.find((p) => p.headings.includes("Stock"))!.part);
});

test("search: accents and case ignored, bounded, own documents only", () => {
  const u = row<{ id: number }>("INSERT INTO user (account, name) VALUES ('a@l', 'a') RETURNING id")!.id;
  const other = row<{ id: number }>("INSERT INTO user (account, name) VALUES ('b@l', 'b') RETURNING id")!.id;
  run("INSERT INTO resource (name, url, markdown, characters, owner_id, public) VALUES ('Guide', 'https://x', ?, ?, ?, 0)", md, md.length, u);
  const r = search(u, "SELL out DEFILE");
  expect(r.shown[0].p.text).toContain("défilé");
  expect(search(u, "lorem").shown.reduce((n, s) => n + s.p.text.length, 0)).toBeLessThanOrEqual(SEARCH_CHARS);
  expect(search(other, "sell").shown).toHaveLength(0);
  expect(readPart(u, 1, 999).part).toBe(cut(1, md).parts);
  expect(() => readPart(other, 1)).toThrow();
});
