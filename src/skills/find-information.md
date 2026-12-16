# Find where an information is (field, table, date, key)

User asks: "où est la date dans la table X ?", "existe-t-il une mesure qui donne… ?", "quel champ pour… ?", "est-ce que X existe dans le dataset ?".

## Flow
1. `sql` with the user's word in every model of the chat: `SELECT table_name, name, data_type FROM model_column WHERE dataset_id IN (…) AND (name LIKE '%date%' OR description LIKE '%date%')`, the same on `measure` (then a synonym or a translation: date / jour / week, key / code).
2. The candidate table's columns and relationships (`model_column`, `relationship`): a date may be in another table, joined by a key.
3. For a measure: `measure.expression` and the DOCUMENTATION models, then the documents (`search_documents`, `read_document`).
4. Answer with the exact name (`'Table'[Column]` or `[Measure]`), its type and one line on how to use it. When what they want does not exist, say it only after steps 1 to 3, and give the closest option.

## Rules
- Never say something does not exist because the first search is empty.
- A name found only in a documentation and not in the model is said as such ("documentée, absente du modèle").
