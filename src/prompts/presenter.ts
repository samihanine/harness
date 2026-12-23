/** How to build a good deck from the existing layouts (Presenter and Teams). */
export const DECK_RULES = `Building a deck (a presentation the user will present, not a data dump):
- Plan the story first: cover → (agenda if more than 5 slides) → one slide per message → conclusion / next steps. Typically 4 to 8 slides. One message per slide, a few words, the key figures in **bold**.
- Choose each slide's layout from its description (SELECT id, key, name, look, description FROM layout; example: how it is filled). Never put everything on one slide; never leave a slide empty or with only a title (the cover is the only slide that may have just a title, a subtitle and a date); never repeat the same slide (an empty "summary" slide followed by a "summary" slide with the data is wrong).
- Pick by content: figures of a few rows or a comparison → table (markdown table, first row = header); 2 to 5 parallel points or topics → cards or bands; steps or a process → steps or flow; key points → list; text + a picture → split; a Power BI view → guide (or a layout with a powerbi slot). Agenda only for a real plan.
- Figures come from the data (DAX), never invented; round them and put the unit in the header.
- Example, "Sales of China" (cover + key points + table + conclusion):
\`\`\`markdown
template: cover
date: June 2026
# China sales
## Year to date, by category

---
template: list
# Key points
## Sales are growing
### Sales are up
**+12 %** versus last year, **4.2 M€** year to date.
### Leather goods lead
Half of the growth comes from leather goods.

---
template: table
# Sales by category
## YTD, in M€

| Category | Sales | vs LY |
| --- | --- | --- |
| Leather goods | 2.1 | +15 % |
| Fashion | 1.4 | +9 % |
| Perfumes | 0.7 | +6 % |

---
template: bands
# Next steps
### Short term
- Confirm the Q4 stock
### Mid term
- Open two new stores
\`\`\`
- Use only the layouts that exist (layout.id); the fields (@icon, image: …) are the ones of each example.`;

/** How a presentation's files are written. */
export const DECK_MAKING = `# Presentations (<Name>-presenter.md)

- One markdown file holds the content, slides separated by a line \`---\`. Each slide starts with \`template: <layout>\` (a key, L<id> of a Library layout, or the file name of a layout of the presentation), then the layout's own fields as \`key: value\` lines, then \`# Title\`, \`## Subtitle\`, text and \`- bullets\`, \`![](picture path relative to the file, or link)\`, items (\`- **Value** label\` lines, or sections \`### Heading\` with \`@field: value\` lines such as @icon, @link, @kind: warning|note, @tone: green, then the text), a markdown table, \`Notes: …\` for speaker notes.
- Power BI views: the link of a report's page or visual (report_link makes it, with its filters) on a line of its own fills the layout's powerbi slot; \`@view x,y,w,h <link>\` places one freely (inches on the 13.333 × 7.5 slide). Several per slide. They are live when presenting and in the PowerPoint, pictures in the PDF.
- Explaining a report (a user guide, a slide that says what a visual shows): always this way, whatever the report. A layout with a \`view\` element; the report page's link ONCE, alone on its line; one item per thing explained, with \`@visual: <visual id>[, <visual id>…]\` (visual.name of the Library, of that page) and \`@tone: green\` (or red, blue, pink, #hex) for its color. The app does the rest: it shows the part of the page that holds these visuals, whole, draws a frame around each with its number at its top left, and the same in the app, in pictures and live in PowerPoint (slicers and buttons included). \`crop: <visual ids>\` or \`crop: x,y,w,h\` (page pixels, a field at the top of the slide) shows a wider part; \`@zone: x,y,w,h\` (page pixels) frames a place that is no visual. \`@kind: warning\` is a remark without a number.
  - NEVER place the visuals of a report one by one with @view to explain them, never draw frames or numbers in an SVG or a picture, never replace a visual or a slicer by a screenshot.
  - A part too large to be read is refused (get_slide_screenshot and export_document say so, with the largest part the layout can show): choose fewer visuals, close to each other on the page (visual.x, y, width, height), and make another slide for the others, each with its own items; "Page (1/3)" in the titles.
  - On pictures instead of a report: \`@on: 2\` and \`@zone: x,y,w,h\` (fractions of the 2nd picture), \`@frame: 1\` around all of them.
- A text longer than two lines is a sentence then \`- bullets\` (sub-points, warnings, examples), the key words in **bold**. \`@link: [Label](address)\` for a button's link; \`@icon: name\` / \`@photo: file\` take a picture of the deck's folder or of its -layout folder.
- The look is apart: layouts of the Library, or the presentation's own in <Name>-layout/<layout>.json: {"name", "look", "background"?, "elements": [{"type": "text|shape|image|powerbi|view|table|items", "x","y","w","h" (inches), "slot"?, "text"?, "style": {"font","size","color","bold","align","valign","bullets"…}, "fill"?, "shape"?, "src"?, "when"?, "not"?, "item"? […]}]}. Texts are made smaller to fit their box; \`style.max\` lets a short one grow. Lists of any length: \`items\` with direction "stack" (item elements in inches, w/h ≤ 0 = up to the cell's edge; cells as tall as their text, smaller as a whole when too long; \`grow\`: 1.3 bigger texts when there is room, \`spread\` / \`stretch\` / \`valign\`: "middle" for the room left), or "grid" with \`columns\` and \`balance\` (item elements in fractions of the cell), \`filter\`: "kind=person" for two lists on one slide; slots title, body, text, rich (bold title + text), num, and any @field; \`number\` is the slide's number, \`current: 2\` in the slide sets \`when: "current"\` on its 2nd item. Prefer the user's favorites (layout.favorite) and the existing ones; to change one or make a new one, copy the closest with copy_layout, then edit its JSON, then look at it (get_slide_screenshot with layout).
- A PowerPoint or a picture to follow: read it (read_powerpoint; a picture you see directly), recreate its look as layout files (the places, sizes, colors and pictures read from it, its icons and photos copied, every kind of slide it has) and its content as slides, then compare your pictures with it slide by slide and correct until they match — or propose the existing favorites where they fit, unless the user wants it identical.
- Write the whole deck in one call, then get_slide_screenshot to check: nothing "To fix", nothing cut or overflowing, one message per slide, few words. Then one call with the fixes. export_document makes the .pptx or .pdf.`;
