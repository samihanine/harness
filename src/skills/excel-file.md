# Make an Excel file

User asks: "fais-moi un Excel de…", "exporte… dans un classeur", "un fichier avec les données de…".

## Flow
1. Check the data with `run_dax` (exact names, filters, a reasonable number of rows).
2. One `sql` call: the analysis (INSERT INTO analysis), its source (type 'semantic_model', dataset_id), its tables with their columns (group columns = rows, value columns = measures), filters, sort and number formats; conditional formats if they help.
3. `get_table_data` on each table: the figures match the query, nothing is missing.
4. `attach_document` (kind analysis): the workbook's tables are CUBE formulas connected to Power BI. The chat answer: what the file holds in one or two lines, the key figure in inline code.

## Rules
- Figures come from the model, never typed from memory.
- One table per subject (its name is its sheet), clear column names.
