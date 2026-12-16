/** The documents of the library (resource: SharePoint / OneDrive files as markdown), read a bounded piece at a time. */
import { z } from "zod";
import { PART_CHARS, SEARCH_CHARS, readPart, search } from "@server/library/passages";
import { tool } from "../tool";

const where = (headings: string[]) => headings.filter(Boolean).join(" › ");

export const searchDocuments = tool({
  name: "search_documents",
  description: `Search the documents (resource) by keywords: returns the passages that match best (all the words first; accents and case ignored), at most ${SEARCH_CHARS.toLocaleString("en")} characters, each with its document, part and section. Use several precise words (a measure name, a business term, a code), in the documents' language; try synonyms or another language when nothing fits. Then read_document on a part to see more around a passage.`,
  args: z.object({
    query: z.string().describe("Keywords, e.g. \"sell out definition\" or \"MTD calendar\"."),
    ids: z.array(z.number().int()).optional().describe("Only these documents (resource.id); default: all of them."),
  }),
  async run(a, ctx) {
    const r = search(ctx.userId, a.query, a.ids);
    if (!r.shown.length) return `No passage of the ${r.documents} document(s) contains ${r.terms.map((t) => `"${t}"`).join(", ")}: try other words (synonyms, the other language, a shorter term).`;
    const head = `${r.total} matching passage(s) in ${r.documents} document(s); the ${r.shown.length} best:`;
    return [head, ...r.shown.map((s) => `### Document ${s.d.id} "${s.d.name}" — part ${s.p.part}/${s.d.parts}${where(s.p.headings) ? ` — ${where(s.p.headings)}` : ""}\n${s.p.text}`)].join("\n\n");
  },
});

export const readDocument = tool({
  name: "read_document",
  description: `Read a document (resource.id) one part at a time (about ${PART_CHARS.toLocaleString("en")} characters, in order). Part 1 comes with the outline: which part holds which section. Read only the parts you need (search_documents finds them); a document is never given whole at once.`,
  args: z.object({
    id: z.number().int().describe("resource.id"),
    part: z.number().int().min(1).optional().describe("The part to read (default 1)."),
  }),
  async run(a, ctx) {
    const r = readPart(ctx.userId, a.id, a.part);
    const d = r.doc;
    const outline = r.part === 1 && d.outline.length ? `Outline:\n${d.outline.slice(0, 80).map((o) => `${o.heading} — part ${o.part}`).join("\n")}${d.outline.length > 80 ? "\n…" : ""}\n\n` : "";
    let section = "";
    const body = r.passages
      .map((p) => {
        const s = where(p.headings);
        const line = s && s !== section ? `[${s}]\n` : "";
        section = s;
        return `${line}${p.text}`;
      })
      .join("\n\n");
    const next = r.part < d.parts ? `\n\n(Part ${r.part + 1} next: read_document id ${d.id} part ${r.part + 1}.)` : "\n\n(End of the document.)";
    return `Document ${d.id} "${d.name}" — part ${r.part} of ${d.parts}.\n\n${outline}${body}${next}`;
  },
});
