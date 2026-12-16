# When you do not find an information

Applies to every question, before an answer like "je n'ai pas trouvé", "je ne peux pas lire", "ça n'existe pas".

## Checklist (in this order, all of it)
1. The model's names: `sql` (LIKE on model_column / measure) (the exact word, a synonym, a value).
2. The formula or the data: `measure.expression` (sql) (model, then every DOCUMENTATION model), `run_dax` on the right tables.
3. The documents of the library: `search_documents` with several words (synonyms, the other language), then `read_document` on the parts that relate.
4. The other models and reports of the chat.

## Then
- Found: answer, with the source in a short phrase.
- Not found: say precisely what you checked (models, documentation models, pages) in one line, what is missing, and the closest thing you can offer (a deduced formula flagged as a deduction, the nearest measure). Ask one specific question if it unblocks you.
- A permission error on a model ("accès refusé") is reported as such for that model, and the other sources are still checked: it is not "the information does not exist".
- Admit a mistake in one line when you were wrong, then correct it.
