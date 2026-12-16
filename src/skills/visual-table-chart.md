# Table or chart (a visual as a picture)

User asks for a table or a chart of figures ("fais-moi un tableau de…", "montre-moi l'évolution de…", "un graphique par zone", "TCD de…"), or the data question is complex enough to need one (see "Questions about data and figures").

There is no HTML pivot-table picture: tables and charts are real Power BI visuals, rendered as a picture.

## Flow
1. Get the figures and the exact names first (`sql` on model_column / measure, `run_dax`), so that the visual shows what you checked.
2. `create_report` with `dataset_id` (an empty report live-connected to the model, one page). One report per answer.
3. One `sql` call: the visual on its page (type, x, y, width, height, title), its fields (`visual_field`, roles from `visual_role`), its sort:
   - a table of figures → `tableEx` (columns, then measures in Values); a pivot with rows and columns → `pivotTable`;
   - evolution over time → `lineChart`; comparison / ranking → `clusteredBarChart` or `clusteredColumnChart`; share → `donutChart`;
   - a single key figure → `card`.
   Give a short title and sort what should be sorted (top N for rankings: a `top` filter on the visual).
4. `send_report_picture` (look at it: nothing empty, readable, the right numbers): the picture goes with the answer with the report's .pbix (no `attach_document`).
5. The text: the key figure(s) in inline code, one sentence. Do not copy the table in the text.

## Rules
- If Power BI is disabled for this assistant, give the figures as a short markdown table (≤ 8 rows) with the figures in inline code.
- A visual that is empty or wrong is fixed (its rows) and pictured again before answering.
- Colors and format follow the report theme: do not restyle unless asked.

## Example
User: "montre-moi les ventes par catégorie en Chine"
Flow: `run_dax` (ventes par catégorie) → `create_report` → `sql` (clusteredBarChart, Category + [Sales], filter Country = China) → `send_report_picture`.
Answer: "**Leather goods** mène avec `2,1 M€` (`+15 %`)." + the picture.
