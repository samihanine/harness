/**
 * The Presenter on its rows: a new presentation (the company's layouts), agent turns on it when messages are given
 * (else three sample slides), then its pictures, PowerPoint and PDF (.local/slides-*.png, .local/slides.pptx,
 * .local/slides.pdf).  HUB_DB=/tmp/check.db bun scripts/checks/slides.ts ['<message>' ['<answer>'…]]
 */
import { runChat } from "@server/agent/run";
import { deckPdf, deckPptx, slidePictures } from "@server/slides/render";
import { closeBrowser } from "@server/capture/browser";
import { presentationDeck } from "@server/presenter/deck";
import { asUser, row, run } from "@server/db";
import { defaultUserId, userOf } from "@server/ms/auth";
import "@server/elements/presentation";

const userId = defaultUserId() ?? userOf("slides-check@local");
const layout = (key: string) => row<{ id: number }>("SELECT id FROM layout WHERE key = ? AND builtin = 1", key)!.id;
const id = Number(run("INSERT INTO presentation (title, owner_id) VALUES ('Check', ?)", userId).lastInsertRowid);
const messages = process.argv.slice(2);
if (!messages.length) {
  const slide = (position: number, key: string, markdown: string) => run("INSERT INTO slide (presentation_id, position, layout_id, markdown) VALUES (?, ?, ?, ?)", id, position, layout(key), markdown);
  slide(1, "cover", "# Revenue review\n\nQ3 — sales team");
  slide(2, "kpis", "# Key figures\n\n- **458** opportunities\n- **12.4 M€** pipeline\n- **31 %** win rate");
  slide(3, "content", "# Next steps\n\n- Focus on the West region\n- Close the top 10 deals\n- Review the forecast weekly");
}
const conv = `slides-${Date.now()}`;
for (const message of messages) {
  let text = "";
  console.log(`\n=== USER: ${message}`);
  await asUser(userId, () => runChat({ conversationId: conv, screen: "presenter", message, scope: { item: { kind: "presentation", id } } }, (e) => {
    if (e.type === "text") text += e.text;
    else if (e.type === "tool" && e.status !== "running") console.log(`[${e.name} ${e.status} ${e.ms}ms${e.images ? ` 🖼${e.images}` : ""}] ${JSON.stringify(e.args).slice(0, 160)}\n   → ${(e.result ?? "").slice(0, 240).replace(/\n/g, " ")}`);
    else if (e.type === "effect" && e.name === "ask") console.log(`[ASK] ${JSON.stringify(e.data).slice(0, 300)}`);
    else if (e.type === "error") console.log(`[ERROR] ${e.error}`);
  }, new AbortController().signal));
  console.log(`--- answer ---\n${text}`);
}
const deck = presentationDeck(id);
await Bun.write(".local/slides.md", deck.markdown);
const t = Date.now();
const pics = await slidePictures(deck.markdown, deck.templates);
console.log(`${pics.pictures.length} pictures in ${Date.now() - t} ms`);
for (const [i, p] of pics.pictures.entries()) await Bun.write(`.local/slides-${i + 1}.png`, p);
await Bun.write(".local/slides.pptx", await deckPptx(deck.markdown, deck.templates, deck.title));
await Bun.write(".local/slides.pdf", await deckPdf(deck.markdown, deck.templates));
console.log("Written: .local/slides.md, slides-*.png, slides.pptx, slides.pdf");
await closeBrowser();
