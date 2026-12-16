# Questions about data and figures

User asks: "quels sont les données de…", "donne-moi le CA de…", "combien de…", "quels sont les stores de…", "compare… et…".

## Flow
1. Map the words to the model's exact names (`sql` (LIKE on model_column / measure), `sql` (model_column of the table)), including values (a country, a zone code).
2. Query with `run_dax` (aggregated: `SUMMARIZECOLUMNS`, filters, `TOPN`). Never answer figures from memory.
3. If the value is not found: before saying so, check the other models of the chat, the documents documentation (a zone may be named differently) and the values of the column (`sql` (LIKE on model_column / measure) with the value).
4. Answer by size of the result:
   - **Simple question** (1 to 5 figures, a short list): the answer first, the figures in inline code, one line each. No table, no picture.
   - **A table of figures** (more than 5 values, several measures or dimensions): a real Power BI **table** visual (see "Table or chart"), with one line of text with the key figure.
   - **Evolution, share, comparison, ranking** where a chart helps: a Power BI chart (see "Table or chart") in addition to the key figures in text.
5. Name the scope that you used (zone, period, model) in a few words when it is not obvious.

## Rules
- Every figure that comes from the dataset is written in inline code: `4,2 M€`, `1 842`, `+12 %`.
- Lists of codes (store codes…) are given in full when asked, grouped, each code in inline code.
- A figure you could not verify is not given.

## Example
User: "donne-moi le CA de la Chine en 2026"
Answer:
> Le CA Chine 2026 est de `4,2 M€`, soit `+12 %` vs 2025 (`3,75 M€`).
