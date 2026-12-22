/**
 * The Presenter on its files: a presentation of three slides in a project (the company's layouts), then its pictures,
 * PowerPoint and PDF (.local/slides-*.png, .local/slides.pptx, .local/slides.pdf).
 * HUB_DB=/tmp/check.db HUB_DATA_DIR=/tmp/check bun scripts/checks/slides.ts
 */
import { join } from "node:path";
import { deckPdf, deckPptx, slidePictures } from "@server/slides/render";
import { closeBrowser } from "@server/capture/browser";
import { projectDeck } from "@server/presenter/deck";
import { asUser } from "@server/db";
import { defaultUserId, userOf } from "@server/ms/auth";
import { createProject } from "@server/projects";

const TEXT = `template: cover
# Revenue review

Q3 — sales team

---
template: kpis
# Key figures

- **458** opportunities
- **12.4 M€** pipeline
- **31 %** win rate

---
template: content
# Next steps

- Focus on the West region
- Close the top 10 deals
- Review the forecast weekly
`;
await asUser(defaultUserId() ?? userOf("slides-check@local"), async () => {
  const project = await createProject({ name: "Slides check" });
  await Bun.write(join(project.path, "Check-presenter.md"), TEXT);
  const deck = await projectDeck(project, "Check-presenter.md");
  const t = Date.now();
  const pics = await slidePictures(deck.markdown, deck.templates);
  console.log(`${pics.pictures.length} pictures in ${Date.now() - t} ms`);
  for (const [i, p] of pics.pictures.entries()) await Bun.write(`.local/slides-${i + 1}.png`, p);
  await Bun.write(".local/slides.pptx", await deckPptx(deck.markdown, deck.templates, deck.title));
  await Bun.write(".local/slides.pdf", await deckPdf(deck.markdown, deck.templates));
  console.log("Written: .local/slides-*.png, slides.pptx, slides.pdf");
});
await closeBrowser();
process.exit(0);
