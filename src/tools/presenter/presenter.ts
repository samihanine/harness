/**
 * The presentations' own tools: pictures of slides (or of a layout with its example) as the app draws them (a second,
 * no Microsoft call; Power BI views pictured with their filters), the Library's layouts as files to change, and a
 * PowerPoint of the project read to recreate its look as layouts.
 */
import { z } from "zod";
import { mkdir, writeFile } from "node:fs/promises";
import { baseName, folderOf, kindOf, layoutFolder } from "@shared/files";
import { exampleFor, slideBlocks, templateSlots } from "@shared/slides";
import { row } from "@server/db";
import { Pptx } from "@server/pptx/ooxml";
import { slidePictures as pptxPictures } from "@server/pptx/render";
import { slidePictures } from "@server/slides/render";
import { layoutTemplate, ownLayouts, projectDeck } from "@server/presenter/deck";
import { inProject, resolvePath } from "@server/projects";
import { deckViewProblems } from "@server/projects/documents";
import { changing } from "../files/common";
import { bytesOf } from "../files/files";
import { base64, tool, type ToolContext } from "../tool";

/** How long a picture of slides waits for its Power BI views (each new filter set loads its page again). */
const POWERBI_WAIT = 25_000;

const presenter = (ctx: ToolContext, path: string) => {
  const p = inProject(ctx.project, path);
  if (kindOf(p) !== "presenter") throw new Error(`${p} is not a -presenter.md file.`);
  return p;
};
const visibleLayout = (ctx: ToolContext, id: number) => {
  const t = row("SELECT 1 FROM layout WHERE id = ? AND (public = 1 OR builtin = 1 OR owner_id = ?)", id, ctx.userId) ? layoutTemplate(id) : undefined;
  if (!t) throw new Error(`No layout ${id} (SELECT id, key, name, look FROM layout).`);
  return t;
};

export const getSlideScreenshot = tool({
  name: "get_slide_screenshot",
  description: "Pictures of a presentation's slides as the user sees them (up to 8; the first 8 when none given), Power BI views included: check the look after a change (texts that overflow, empty slots, a view cut badly). With layout_id (Library) or layout (a file name of its -layout folder) instead: that layout drawn with its example content.",
  args: z.object({ path: z.string().optional().describe("The -presenter.md file."), slides: z.array(z.number().int().min(1)).max(8).optional().describe("Slide numbers (1 = first)."), layout_id: z.number().int().optional(), layout: z.string().optional() }),
  async run(a, ctx) {
    ctx.status("Drawing the slides…");
    if (a.layout_id || a.layout) {
      let t = a.layout_id ? visibleLayout(ctx, a.layout_id) : undefined;
      if (!t) {
        const { layouts, errors } = await ownLayouts(ctx.project, presenter(ctx, a.path ?? ""));
        t = layouts.find((l) => l.id === a.layout!.replace(/\.json$/i, ""));
        if (!t) throw new Error(`No layout "${a.layout}" (${layouts.map((l) => l.id).join(", ") || "none"}).${errors.length ? ` ${errors.join(" | ")}` : ""}`);
      }
      const { pictures } = await slidePictures(exampleFor(t).replace(/^---\n/, ""), [t], [1]);
      return { text: `Layout "${t.name}" with its example.`, images: pictures.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
    }
    const path = presenter(ctx, a.path ?? "");
    const deck = await projectDeck(ctx.project, path);
    const wanted = a.slides?.length ? a.slides : Array.from({ length: Math.min(8, deck.count) }, (_, i) => i + 1);
    const missing = wanted.filter((n) => n > deck.count);
    if (missing.length || !deck.count) throw new Error(`${path} has ${deck.count} slide(s).`);
    // Only the wanted slides are prepared; the look is checked without waiting long for Power BI (views still loading are grey boxes).
    const blocks = slideBlocks(deck.markdown);
    const { pictures, late } = await slidePictures(wanted.map((n) => blocks[n - 1]).join("\n\n---\n\n"), deck.templates, undefined, 1280, POWERBI_WAIT);
    const note = late ? ` ${late} Power BI view(s) still loading are drawn as grey "Power BI view" boxes: they are fine (live in the app); check their content with get_report_screenshot or get_visual_data, not by calling this again.` : "";
    const problems = await deckViewProblems(deck, wanted);
    const fix = [...deck.errors, ...problems];
    return { text: `Slides ${wanted.join(", ")} of ${deck.count}.${note}${fix.length ? `\nTo fix: ${fix.join(" | ")}` : ""}`, images: pictures.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
  },
});

export const copyLayout = tool({
  name: "copy_layout",
  description: "Copy Library layouts as JSON files in a presentation's own -layout folder, to change them for it (read_file, edit_file): the deck then uses the copy by its file name. A new look is best started from the closest layout. Returns each layout's slots.",
  args: z.object({ path: z.string().describe("The -presenter.md file."), layouts: z.array(z.object({ id: z.number().int(), name: z.string().regex(/^[\w-]+$/).optional().describe("Its file name (default: the layout's key).") })).min(1).max(12) }),
  changes: true,
  async run(a, ctx) {
    const dir = layoutFolder(presenter(ctx, a.path));
    const files = a.layouts.map((l) => {
      const { id, favorite: _f, builtin: _b, ...t } = visibleLayout(ctx, l.id);
      return { path: `${dir}/${l.name ?? id}.json`, t: { ...t, name: l.name ?? t.name }, slots: templateSlots({ id, ...t }) };
    });
    await changing(ctx, `Layouts in ${dir}`, files.map((f) => f.path), async () => {
      await mkdir(resolvePath(ctx.project, dir), { recursive: true });
      for (const f of files) await writeFile(resolvePath(ctx.project, f.path), JSON.stringify(f.t, null, 2));
    });
    return files.map((f) => `${f.path} — slots: ${[...new Set(f.slots as Iterable<string>)].join(", ")}`).join("\n");
  },
});

export const readPowerPoint = tool({
  name: "read_powerpoint",
  description:
    "A PowerPoint of the project: each slide's shapes (kind, place and size in inches, texts with their size, pictures) and pictures of the slides as PowerPoint draws them. Its pictures are saved in a folder next to it (usable in a layout or a slide by their path). To recreate its look as layout files, then its content as slides.",
  changes: true,
  args: z.object({ path: z.string().describe("The .pptx."), slides: z.array(z.number().int().min(1)).max(8).optional() }),
  async run(a, ctx) {
    const path = inProject(ctx.project, a.path);
    const data = await bytesOf(ctx, path);
    const pptx = await Pptx.load(data);
    const all = await pptx.structure();
    const wanted = a.slides?.length ? a.slides : all.slice(0, 6).map((s) => s.number);
    ctx.status("Reading the PowerPoint…");
    // Its pictures as files of the project: layouts and slides can use them (logos, photos).
    const dir = [folderOf(path), `${baseName(path)}-images`].filter(Boolean).join("/");
    const media = new Map<string, Uint8Array>();
    for (const s of all.filter((x) => wanted.includes(x.number)))
      for (const sh of s.shapes)
        if (sh.image && !media.has(sh.image.file)) {
          const bytes = await pptx.media(sh.image.file).catch(() => undefined);
          if (bytes) media.set(sh.image.file, bytes);
        }
    const saved = (file: string) => `${dir}/${file.split("/").pop()}`;
    if (media.size)
      await changing(ctx, `Pictures of ${path}`, [...media.keys()].map(saved), async () => {
        await mkdir(resolvePath(ctx.project, dir), { recursive: true });
        for (const [file, bytes] of media) await writeFile(resolvePath(ctx.project, saved(file)), bytes);
      });
    const text = all
      .filter((s) => wanted.includes(s.number))
      .map((s) => [`## Slide ${s.number}${s.layout ? ` (layout "${s.layout}")` : ""}`, ...s.shapes.map((x) => `- ${x.kind}${x.placeholder ? ` [${x.placeholder}]` : ""} at ${x.x},${x.y} size ${x.w}×${x.h}${x.text ? `: ${JSON.stringify(x.text.slice(0, 300))}` : ""}${x.image ? ` picture ${media.has(x.image.file) ? saved(x.image.file) : "(not readable)"}` : ""}${x.rows ? ` table ${JSON.stringify(x.rows).slice(0, 300)}` : ""}`)].join("\n"))
      .join("\n\n");
    const pics = await pptxPictures(data, wanted, 1000).catch(() => [] as Buffer[]);
    return { text: `${all.length} slides.\n${text}`, images: pics.map((p) => ({ mediaType: "image/png", data: base64(p) })) };
  },
});
