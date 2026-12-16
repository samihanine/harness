/**
 * The rows of a report give back its files: each .pbix given (or .local/*.pbix) is read (the old format as PBIR),
 * projected to rows and generated again; every file must be the same JSON (keys' order aside).
 *   bun scripts/checks/rows.ts [file.pbix…]
 */
import { readdirSync } from "node:fs";
import { pbixParts } from "@server/pbi/pbix";
import { isLegacy, legacyToPbir } from "@server/pbi/legacy";
import { partText } from "@server/pbi/definitions";
import { generate, project } from "@server/pbi/rows";

const files = process.argv.slice(2).length ? process.argv.slice(2) : readdirSync(".local").filter((f) => f.endsWith(".pbix")).map((f) => `.local/${f}`);
const sorted = (v: unknown): unknown => (Array.isArray(v) ? v.map(sorted) : v && typeof v === "object" ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => a.localeCompare(b)).map(([k, x]) => [k, sorted(x)])) : v);
const norm = (t: string) => { try { return JSON.stringify(sorted(JSON.parse(t.replace(/^﻿/, "")))); } catch { return t; } };
let failed = 0;
for (const file of files) {
  let parts = await pbixParts(new Uint8Array(await Bun.file(file).arrayBuffer()));
  if (isLegacy(parts)) parts = legacyToPbir(parts).parts;
  const rows = project(parts);
  const fail = (s: string) => { throw new Error(`unexpected field resolution: ${s}`); };
  const out = generate(rows, { field: fail, columnType: () => undefined, valueType: () => undefined });
  const before = new Map(parts.map((p) => [p.path, norm(partText(p))]));
  const after = new Map(out.parts.map((p) => [p.path, norm(partText(p))]));
  const diffs = [...new Set([...before.keys(), ...after.keys()])].filter((k) => before.get(k) !== after.get(k));
  console.log(`${file}: ${rows.pages.length} pages, ${rows.visuals.length} visuals, ${rows.fields.length} fields, ${rows.properties.length} properties, ${rows.filters.length} filters, ${rows.bookmarks.length} bookmarks, ${rows.measures.length} measures — ${out.errors.length} errors, ${diffs.length} files differ`);
  for (const d of diffs.slice(0, 5)) {
    failed++;
    const a = before.get(d) ?? "(none)", b = after.get(d) ?? "(none)";
    let i = 0; while (i < a.length && a[i] === b[i]) i++;
    console.log(`  ${d}\n    before …${a.slice(Math.max(0, i - 120), i + 200)}\n    after  …${b.slice(Math.max(0, i - 120), i + 200)}`);
  }
  if (out.errors.length) console.log(out.errors.slice(0, 5));
}
process.exit(failed ? 1 : 0);
