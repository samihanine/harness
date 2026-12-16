# Give the DAX of a measure

User asks: "donne la formule DAX de la mesure X", "comment est calculée X ?", "c'est quoi le code de X ?"

## Flow (stop at the first step that gives the formula)
1. `sql`: `SELECT dataset_id, table_name, name, expression FROM measure WHERE name LIKE '%…%'` (the model itself), then `run_dax` on the DOCUMENTATION models' tables. Never say a formula "is not readable with my rights" before this call: the model often exposes only names, and the formula is in the DOCUMENTATION model.
2. If it found nothing: search the exact name (spelling, accents, `%`, spaces) with LIKE in `measure`, then read it again.
3. Still nothing: read the documents (`search_documents` with the measure's and the model's names, then `read_document` on the parts found).
4. Whatever the source, answer with:
   - the exact DAX, complete, in a code block (never shortened, never rewritten);
   - the source in one short phrase ("modèle", "doc DOCUMENTATION …", "document");
   - 2 or 3 lines saying what it does (the filters it sets, the measures it uses). If the formula is only deduced, say "déduction".

## Rules
- Dependencies: if the formula calls other measures (`[Setup Total]`), offer to read them too, or read them if the user wants the whole chain.
- A function that does not exist in the model (e.g. a UDF) is not invented: say it is called in the formula and not defined in what you can read.
- A documented formula may differ from the live model: one short phrase when the source is a documentation.

## Example
User: "donne moi le calcul de la mesure Setup Zone"
Answer:
> **Setup Zone** (doc DOCUMENTATION SCUBA DP) :
> ```dax
> Setup Zone =
> CALCULATE(
>     [Setup Total],
>     Geography[LocationType] <> "Store"
> )
> ```
> Elle prend le setup total hors magasins (entrepôts et autres).
