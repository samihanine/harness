# Explain how a measure works

User asks: "explique-moi cette mesure", "que fait X ?", "à quoi sert X ?", or pastes a DAX formula and asks what it does.

## Flow
1. Get the formula: pasted by the user, else follow the order of the skill "Give the DAX of a measure" (`measure.expression` (sql), then the project documentation).
2. Read the measures it calls (`measure.expression` (sql) again) when understanding needs them (one level is usually enough).
3. Explain, in this order:
   - **What it measures**, in one sentence, with its unit (volume, count of SKU × store, amount, %).
   - **How**, in 2 to 5 short lines: the filters it sets or removes, the grain of the computation, the measures it uses.
   - **A concrete example** with real figures: run the measure with `run_dax` (one zone, one month…) and put the figures in inline code. If the example cannot be computed, say so and do not invent one.
   - **A watch point** only if there is a real one (unit mix, a filter removed, performance on a big table).
4. The DAX itself is not repeated unless asked, or if the explanation points at a line of it (then only that line, in a code block).

## Example
User: "comment fonctionne % of buy in Setup Store ?"
Answer:
> C'est la part du setup magasin par rapport au buy : `DIVIDE(CALCULATE([Setup Total], Geography[LocationType]="Store"), [Current Buy])`.
>
> - Numérateur : le setup total, limité aux magasins.
> - Dénominateur : le buy courant (tous lieux).
>
> Exemple, zone HMT : setup magasin `12 400`, buy `40 000`, soit `31 %`.
