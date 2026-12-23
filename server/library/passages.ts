/**
 * Documents read by the AI a bounded piece at a time: a document's markdown cut into passages (paragraphs kept whole,
 * each with the headings above it) grouped into parts. A search by keywords returns the best passages of all
 * documents; a part is read in order (an outline says which part holds which heading). So whatever the documents'
 * size, one call never gives more than a fixed number of characters: the conversation does not fill up with them.
 */
import { rows } from "../db";
import { allowedSql } from "./access";

/** A passage: a few paragraphs under the same headings. */
export type Passage = { doc: number; part: number; headings: string[]; text: string };
type Doc = { id: number; name: string; description: string | null; key: string; passages: Passage[]; parts: number; outline: { heading: string; part: number }[] };

export const PASSAGE_CHARS = 1_200;
export const PART_CHARS = 6_000;
/** At most this many characters of passages per search. */
export const SEARCH_CHARS = 8_000;

const cache = new Map<number, Doc>();

/** Cut a markdown text into passages and parts (pure: tested on its own). */
export function cut(doc: number, markdown: string) {
  const passages: Passage[] = [];
  const outline: { heading: string; part: number }[] = [];
  const headings: string[] = [];
  let part = 1;
  let partChars = 0;
  let buffer: string[] = [];
  let bufferChars = 0;
  const flush = () => {
    if (!buffer.length) return;
    const text = buffer.join("\n\n");
    if (partChars && partChars + text.length > PART_CHARS) (part++, (partChars = 0));
    passages.push({ doc, part, headings: [...headings], text });
    partChars += text.length;
    buffer = [];
    bufferChars = 0;
  };
  // A paragraph longer than a passage (a big table, a long list) is cut at its lines.
  const pieces = (p: string) => {
    if (p.length <= PASSAGE_CHARS) return [p];
    const out: string[] = [];
    let cur = "";
    for (const line of p.split("\n"))
      for (const l of line.match(new RegExp(`[\\s\\S]{1,${PASSAGE_CHARS}}`, "g")) ?? [""]) {
        if (cur && cur.length + l.length + 1 > PASSAGE_CHARS) (out.push(cur), (cur = ""));
        cur = cur ? `${cur}\n${l}` : l;
      }
    if (cur) out.push(cur);
    return out;
  };
  for (const block of markdown.replace(/\r\n/g, "\n").split(/\n\s*\n/)) {
    const p = block.trim();
    if (!p) continue;
    const h = p.match(/^(#{1,6})\s+(.+)$/);
    if (h && !p.includes("\n")) {
      flush();
      headings.splice(h[1].length - 1);
      headings[h[1].length - 1] = h[2].trim();
      for (let i = 0; i < headings.length; i++) headings[i] ??= "";
      if (partChars && partChars + PASSAGE_CHARS > PART_CHARS) (part++, (partChars = 0));
      outline.push({ heading: `${"  ".repeat(h[1].length - 1)}${h[2].trim()}`, part });
      continue;
    }
    for (const piece of pieces(p)) {
      if (bufferChars && bufferChars + piece.length > PASSAGE_CHARS) flush();
      buffer.push(piece);
      bufferChars += piece.length;
    }
  }
  flush();
  return { passages, parts: Math.max(1, passages.at(-1)?.part ?? 1), outline };
}

/** The documents the user may read (public or theirs), cut once per version. */
function docs(userId: number, ids?: number[]): Doc[] {
  const where = ids?.length ? ` AND id IN (${ids.map(() => "?").join(", ")})` : "";
  const list = rows<{ id: number; name: string; description: string | null; markdown: string | null; last_refresh: string | null; characters: number | null }>(
    `SELECT id, name, description, markdown, last_refresh, characters FROM resource WHERE (public = 1 OR owner_id = ?)${allowedSql("resource")}${where}`,
    userId,
    ...(ids ?? []),
  );
  return list.map((r) => {
    const key = `${r.last_refresh}:${r.characters}`;
    const known = cache.get(r.id);
    if (known?.key === key) return { ...known, name: r.name, description: r.description };
    const d = { id: r.id, name: r.name, description: r.description, key, ...cut(r.id, r.markdown ?? "") };
    cache.set(r.id, d);
    return d;
  });
}

/** Lower case, without accents: "Défilé" and "defile" match. */
const norm = (s: string) => s.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase();
const words = (q: string) => [...new Set(norm(q).split(/[^\p{L}\p{N}_%$€]+/u).filter((w) => w.length > 1))];

/** The passages that best match the words (all words present first, then the most occurrences; headings count double). */
export function search(userId: number, query: string, ids?: number[], maxChars = SEARCH_CHARS) {
  const terms = words(query);
  if (!terms.length) throw new Error("Give one or more keywords to search for.");
  const all = docs(userId, ids);
  const scored: { d: Doc; p: Passage; score: number }[] = [];
  for (const d of all)
    for (const p of d.passages) {
      const body = norm(p.text);
      const head = norm(`${d.name} ${p.headings.join(" ")}`);
      let found = 0;
      let score = 0;
      for (const t of terms) {
        const n = body.split(t).length - 1;
        const h = head.split(t).length - 1;
        if (n || h) found++;
        score += Math.min(n, 5) + 2 * Math.min(h, 3);
      }
      if (found) scored.push({ d, p, score: found * 100 + score });
    }
  scored.sort((a, b) => b.score - a.score);
  const out: typeof scored = [];
  let chars = 0;
  for (const s of scored) {
    if (chars + s.p.text.length > maxChars && out.length) break;
    out.push(s);
    chars += s.p.text.length;
  }
  return { terms, total: scored.length, shown: out, documents: all.length };
}

/** One part of a document (the outline of its headings with the first part). */
export function readPart(userId: number, id: number, part = 1) {
  const d = docs(userId, [id])[0];
  if (!d) throw new Error(`No document ${id} you may read (resource.id).`);
  if (!d.passages.length) throw new Error(`Document ${id} "${d.name}" has no text (see resource.error).`);
  const p = Math.min(Math.max(1, part), d.parts);
  return { doc: d, part: p, passages: d.passages.filter((x) => x.part === p) };
}

/** A short line per document: what the AI is told of the chosen ones (never their whole text). */
export function overview(userId: number, ids: number[]) {
  return docs(userId, ids).map((d) => {
    const heads = d.outline.filter((o) => !o.heading.startsWith("    ")).slice(0, 25).map((o) => `${o.heading.trim()} (part ${o.part})`);
    return `- Document ${d.id} "${d.name}"${d.description ? ` — ${d.description}` : ""}: ${d.parts} part(s)${heads.length ? `. Sections: ${heads.join("; ")}` : ""}`;
  });
}
