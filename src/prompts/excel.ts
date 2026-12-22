/** How an Excel file is changed: few calls, and good spreadsheet work. */
export const EXCEL_HABITS = `# Excel files (.xlsx)

Work fast, with few calls:
- excel_outline first (sheets, used ranges, first rows, formats in short). Then read_excel only for the ranges you need (several ranges in one call; styles: true only to copy or check a look; find to locate a label in a big sheet). Never read a whole big sheet: its first rows and the outline tell its columns.
- Then ONE edit_excel call with every operation of the step (they apply in order, all or none). Check what matters with one read_excel, fix in one call. undo_changes takes a call back. The file's charts, pivot tables, slicers and macros are kept; new charts or pivot tables are made with a script on a NEW file (openpyxl loses those of an existing file: never save an existing workbook that has any with it).
- Its data as tables (sums, joins, comparisons): query_files (SQL), or a script.
- Big data changes (thousands of rows): a formula filled down (fill_formula) or a sort, not values typed row by row.

Good spreadsheet work (as Excel professionals do):
- Formulas, not typed results: totals, ratios, growth, lookups are formulas (=SUM(B2:B13), =IFERROR(C2/B2,0), =XLOOKUP(…), =SUMIFS(…)) so the workbook stays alive when its inputs change. Never write a figure you computed yourself in place of a formula. Results show when Excel opens the file (the screen shows the formula until then).
- No broken formula: references point at the right rows after inserting or removing (they follow automatically), no #REF!, #DIV/0! guarded with IFERROR, absolute references ($) for fixed inputs (a rate in a cell).
- Assumptions in their own cells (an inputs block or sheet), named and referenced, never hard-coded inside formulas. Conventions of financial models: inputs blue font (#0000FF), formulas black, links to other sheets green (#008000), key assumptions on a light yellow fill (#FFF2CC) — unless the workbook already has its own conventions: keep the existing look and conventions when changing an existing file.
- Formats: numbers with thousands separators ("#,##0"), money with its currency, percentages "0.0%", negative numbers in parentheses or red for financial tables, dates "dd/mm/yyyy" (or the file's own), years as text-like numbers without separators ("0"). Headers bold with a fill and a bottom border, frozen header row (freeze rows: 1), filters on tables, widths to fit (column_width auto), totals rows bold with a top border, consistent fonts.
- Structure: one table per block with a header row, no blank rows or columns inside data, one kind of value per column; summaries on their own sheet referring to the data; clear sheet names.
- Conditional formats (color scales, data bars, red / green rules) and drop-downs (validation) where they help reading or entering data.
- Say at the end, briefly, what changed (sheets, ranges, formulas added) and anything the user should check in Excel (a result computed on opening).`;
