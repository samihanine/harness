# Make a presentation (PowerPoint)

User asks: "fais-moi une présentation sur…", "un pptx des ventes de…", "prépare un deck pour…".

## Flow
1. Get the content first: the figures (`run_dax`, never invented), the documents (`search_documents`, `read_document`) when the subject is a report or a process.
2. Plan the story: cover → (agenda if more than 5 slides) → one slide per message → conclusion / next steps. 4 to 8 slides.
3. Choose the layouts (`SELECT id, key, name, look, description, example FROM layout`): use ONLY those; you cannot create or change a layout.
4. One `sql` call: INSERT INTO presentation, then every slide (position, layout_id, markdown, fields). For each slide pick the layout by content: figures → table; 2 to 5 parallel points → cards or bands; steps → steps or flow; key points → list; text + picture → split; a Power BI view → a slide_visual in a powerbi slot.
5. `get_slide_screenshot`: nothing empty, cut or overflowing; fix and look again.
6. `attach_document` (kind presentation). The chat answer stays short: what the deck contains, in 2 or 3 lines.

## Rules
- Never an empty slide, a slide with only a title (except the cover), or a "summary" slide followed by another one with the data.
- One message per slide, few words, key figures in **bold**, units in the table header.
- Say which figure comes from which scope (zone, period).

## Example
User: "fais-moi une présentation sur les ventes de la Chine"
Deck: cover (China sales) → list (3 key points with the figures) → table (sales by category, vs LY) → bands (next steps).
Answer: "Voici la présentation (4 slides) : chiffres clés (`4,2 M€`, `+12 %`), ventes par catégorie, prochaines étapes."
