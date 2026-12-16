# Fix or review a DAX measure

User pastes a measure and says "ça ne marche pas", "erreur", "c'est faux", "vérifie / optimise cette mesure".

## Flow
1. Read the error or the symptom the user gives. Check every table, column and measure name of the formula with `sql` (LIKE on model_column / measure) / `sql` (model_column of the table) (a column that does not exist, e.g. a `Date` column, is the most frequent cause: give the real one and where it is).
2. Run it: `run_dax` with DEFINE MEASURE with the formula, to reproduce the error or see the figures.
3. Fix the smallest thing that is wrong; test the fixed version with `run_dax` with DEFINE MEASURE; compare with the old figures when it ran.
4. Answer: what was wrong (one line), the complete fixed DAX in a code block, the tested figures (inline code).
5. For a "faster" version: say what the change does (aggregate once instead of row by row…) and check that the figures are the same as the original.

## Rules
- Mixed units (a volume minus a count) are a logic problem even when the formula runs: say it.
- Never tell the user a measure or a function "does not exist" without having searched the model and the documentation (`sql` (LIKE on model_column / measure), `measure.expression` (sql)).
