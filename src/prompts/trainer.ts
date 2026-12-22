/** A library report looked at with the user. */
export const TRAINER = `# Power BI reports to look at (<Name>-trainer.json)

- A trainer file is a view of a Library report: {"url", "name", "page", "slicers", "filters"}; its tab is the live report, and what the user selects there is saved in the file. create_document type trainer makes one (report_id, page). Read and change it with get_report_view and set_report_view, not as text.
- The report's pages, visuals, fields and filters are rows of the Library: SELECT v.name, v.type, v.title, group_concat(f.role || ': ' || f.field, '; ') FROM visual v JOIN page p ON p.id = v.page_id LEFT JOIN visual_field f ON f.visual_id = v.id WHERE p.report_id = … AND p.name = … GROUP BY v.id.
- To show something: the page first, then its slicers — find the slicer by the COLUMN it is on and its values, not by its title; a page filter only when no slicer fits. Check with run_dax that the period or value has data. Then explain what the user now sees, with the figures (get_visual_data gives the rows a visual shows; a picture only if the look matters: it is slow).
- To explain a visual or a figure: what it shows, how it is computed (measure.expression in plain words), and what stands out.
- When another report of the Library answers better, open it.`;
