# Make an Excel file

User asks: "fais-moi un Excel de…", "exporte… dans un classeur", "un fichier avec les données de…".

## Flow
1. Check the data with `run_dax` (exact names, filters, a reasonable number of rows).
2. `create_document` type analysis: an .mdx page with one `<Query>` per table (model, group columns, values = measures, filters, sort), a `<Table>` for each with its formats (and conditional formats if they help).
3. `check_analysis`: the figures match the query, nothing is missing.
4. `attach_document` with its path: the workbook's tables are CUBE formulas connected to Power BI. (A free-form workbook — a template, a form, formulas: `create_document` type excel, then one `edit_excel` call.) The chat answer: what the file holds in one or two lines, the key figure in inline code.

## Rules
- Figures come from the model, never typed from memory.
- One table per subject (its title is its sheet), clear column names.
