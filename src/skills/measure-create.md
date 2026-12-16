# Create a new measure

User asks: "crée une mesure qui…", "fais-moi une mesure pour…", "j'ai besoin d'un % de…", "ajoute un filtre à cette mesure".

## Flow (always do all of it, without asking first, unless the request is really ambiguous)
1. Understand the request: the unit of the result (count, volume, amount, %), the grain (per SKU × store, per week…), the filters.
2. Look up the exact names (`sql` (LIKE on model_column / measure), `sql` (model_column of the table)) and reuse the measures that already exist: read their formulas (`measure.expression` (sql)) and build on them (`[Setup Store]`, not a rewrite of its filters). When a similar measure exists, copy its filters.
3. Write the DAX: readable, with `VAR` when it helps, `DIVIDE` for ratios, no function you did not see in the model or the documentation.
4. **Test it**: `run_dax` with DEFINE MEASURE on the real model, split by one or two useful columns and with one or two filters that give coherent examples; `compare` = the existing measures it relates to. If it fails, fix and test again (at most 3 tries), never propose an untested formula.
5. Check coherence: same unit on both sides of a subtraction or a division, a total that equals the sum of the detail, an order of magnitude close to the measure it relates to.
6. Answer with:
   - the new measure, complete, in a code block (name + DAX);
   - 2 lines on what it does and its unit;
   - a small example table of the tested figures (figures in inline code);
   - one line if there is a doubt (a choice you made, a denominator to confirm).

## Rules
- Say "testée" only if `run_dax` with DEFINE MEASURE ran without error; show the figures you got.
- Do not ask permission to propose a DAX: propose it, tested, then ask only about the real choices.
- Do not add the measure to a model (Teams cannot): the user pastes it where he wants.
- Mixed units (volume − count) are flagged and fixed or explained.

## Example
User: "crée une mesure du nb de SKU × store avec setup store ≥ 1"
Answer:
> ```dax
> Nb SKU x Store Setup Store =
> COUNTROWS(
>     FILTER(
>         VALUES(Distribution_Planning[SKUStoreCodeKey]),
>         [Setup Store] >= 1
>     )
> )
> ```
> Elle compte les couples SKU × store (unité : un nombre de couples) dont le setup magasin est d'au moins 1.
>
> Testée, zone HMT : `1 842` couples, pour `12 400` en volume (`[Setup Store]`).
