/**
 * The Presenter's tools beyond SQL: pictures of slides (or of a layout with its example) as the app draws them (a
 * second, no Microsoft call; Power BI views pictured with their filters), and an attached PowerPoint read to recreate
 * its look as layouts (layout and layout_element rows).
 */
import { z } from "zod";
import { exampleFor } from "@shared/slides";
import { row, rows } from "@server/db";
import { readStoredFile, saveFile } from "@server/files";
import { Pptx } from "@server/pptx/ooxml";
import { slidePictures as pptxPictures } from "@server/pptx/render";
import { slidePictures } from "@server/slides/render";
import { layoutTemplate, presentationDeck } from "@server/presenter/deck";
import { base64, tool, type ToolContext } from "../tool";

const presentationOf = (ctx: ToolContext, id?: number) => {
  const wanted = id ?? (ctx.item?.kind === "presentation" ? ctx.item.id : undefined);
  if (!wanted) throw new Error("No presentation here: give presentation_id.");
  if (!row("SELECT 1 FROM presentation WHERE id = ? AND owner_id = ?", wanted, ctx.userId)) throw new Error(`No presentation ${wanted}.`);
  return wanted;
};

/** How long a picture of slides waits for its Power BI views (each new filter set loads its page again). */
const POWERBI_WAIT = 25_000;

export const getSlideScreenshot = tool({
  name: "get_slide_screenshot",
  description:
    "Pictures of slides as the user sees them (up to 8; the first 8 when none given), Power BI views included: check the look after a change (texts that overflow, empty slots, a view cut badly). With layout_id instead: a layout drawn with its example content.",
  args: z.object({
    presentation_id: z.number().int().optional(),
    slide_ids: z.array(z.number().int()).max(8).optional().describe("slide.id values (default: the first 8 slides)."),
    layout_id: z.number().int().optional(),
  }),
  async run(a, ctx) {
    ctx.status("Drawing the slides…");
    if (a.layout_id) {
      const t = layoutTemplate(a.layout_id);
      if (!t || !row("SELECT 1 FROM layout WHERE id = ? AND (public = 1 OR owner_id = ?)", a.layout_id, ctx.userId)) throw new Error(`No layout ${a.layout_id}.`);
      const key = `L${a.layout_id}`;
      const markdown = exampleFor({ ...t, id: key }).replace(/^---\n/, "");
      const { pictures } = await slidePictures(markdown, [{ ...t, id: key }], [1]);
      return { text: `Layout ${a.layout_id} "${t.name}" with its example.`, images: pictures.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
    }
    const id = presentationOf(ctx, a.presentation_id);
    const all = rows<{ id: number }>("SELECT id FROM slide WHERE presentation_id = ? AND hidden = 0 ORDER BY position, id", id).map((s) => s.id);
    const wanted = a.slide_ids?.length ? a.slide_ids : all.slice(0, 8);
    const missing = wanted.filter((s) => !all.includes(s));
    if (missing.length) throw new Error(`No visible slide ${missing.join(", ")} in presentation ${id} (slides: ${all.join(", ") || "none"}).`);
    const deck = presentationDeck(id, { slides: wanted });
    // The look is checked without waiting long for Power BI: views still loading are grey boxes (they are live in the app).
    const { pictures, late } = await slidePictures(deck.markdown, deck.templates, undefined, 1280, POWERBI_WAIT);
    const note = late ? ` ${late} Power BI view(s) still loading are drawn as grey "Power BI view" boxes: they are fine (live in the app); check their content with get_page_screenshot or get_visual_data, not by calling this again.` : "";
    return { text: `Slides ${wanted.join(", ")} of ${all.length}.${note}`, images: pictures.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
  },
});

export const readPowerPoint = tool({
  name: "read_powerpoint",
  description:
    "An attached PowerPoint (file id): each slide's shapes (kind, place and size in inches, texts with their size, pictures) and pictures of the slides as PowerPoint draws them. Its pictures are given as file:<id> (usable as layout_element.src). To recreate its look as layouts (INSERT layout and layout_element rows), then its content as slides.",
  args: z.object({ file: z.string(), slides: z.array(z.number().int().min(1)).max(8).optional() }),
  async run(a, ctx) {
    const f = await readStoredFile(a.file.replace(/^file:/, ""));
    const pptx = await Pptx.load(f.data);
    const all = await pptx.structure();
    const wanted = a.slides?.length ? a.slides : all.slice(0, 6).map((s) => s.number);
    ctx.status("Reading the PowerPoint…");
    // Its pictures as files of the app: layouts can use them (logos, photos).
    const media = new Map<string, string>();
    for (const s of all.filter((x) => wanted.includes(x.number)))
      for (const sh of s.shapes)
        if (sh.image && !media.has(sh.image.file)) {
          const bytes = await pptx.media(sh.image.file).catch(() => undefined);
          if (bytes) media.set(sh.image.file, (await saveFile(Buffer.from(bytes), sh.image.file, bytes[0] === 0x89 ? "image/png" : "image/jpeg")).id);
        }
    const text = all
      .filter((s) => wanted.includes(s.number))
      .map((s) => [`## Slide ${s.number}${s.layout ? ` (layout "${s.layout}")` : ""}`, ...s.shapes.map((x) => `- ${x.kind}${x.placeholder ? ` [${x.placeholder}]` : ""} at ${x.x},${x.y} size ${x.w}×${x.h}${x.text ? `: ${JSON.stringify(x.text.slice(0, 300))}` : ""}${x.image ? ` picture file:${media.get(x.image.file)}` : ""}${x.rows ? ` table ${JSON.stringify(x.rows).slice(0, 300)}` : ""}`)].join("\n"))
      .join("\n\n");
    const pics = await pptxPictures(f.data, wanted, 1000).catch(() => [] as Buffer[]);
    return { text: `${all.length} slides.\n${text}`, images: pics.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
  },
});
