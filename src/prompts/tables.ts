/**
 * What the AI is told about each table it reads and writes in SQL (describe_tables adds the columns with their types,
 * defaults and links). `table`: what a row is and how it is used; `columns`: what a column holds when its name does
 * not say it all. Keep these short and exact: they are read at every conversation's start.
 */
export type TableDoc = { group: string; table: string; columns?: Record<string, string> };

export const TABLE_DOCS: Record<string, TableDoc> = {
  user: { group: "users", table: "A person of the app (signed in with Microsoft)." },

  dataset: {
    group: "semantic models",
    table: "A Power BI semantic model of the library (read only: refreshed from Power BI). Its tables, columns, measures, relationships and hierarchies are the next tables.",
    columns: { pbi_id: "Power BI id (run_dax takes this row's id)", source: "tmdl: everything read; info: read with DAX INFO functions (measure formulas may be missing)", public: "1: every user sees it" },
  },
  model_table: { group: "semantic models", table: "A table of a semantic model.", columns: { kind: "date, calculated, parameter, calculation group, or empty", expression: "calculation items or the source / DAX of the table" } },
  model_column: {
    group: "semantic models",
    table: "A column of a model table. In DAX and in report fields: 'table_name'[name].",
    columns: { sample_values: "examples of its values: exact spellings (case matters for filters)", sort_by: "the column it is sorted by" },
  },
  measure: { group: "semantic models", table: "A measure of a model. In DAX and in report fields: [name]. `expression`: its DAX (when readable).", columns: { total: "its value over all the data, when profiled" } },
  relationship: { group: "semantic models", table: "A relationship: from_table[from_column] → to_table[to_column] (many-to-one unless said)." },
  hierarchy: { group: "semantic models", table: "A hierarchy of a model table; `levels`: its columns in order." },

  report: {
    group: "reports",
    table:
      "A Power BI report of the library, added by link, read only: its pages, visuals… show what it holds (to answer, to give as a view, as an example or a source of data). detail 'definition': everything is read; 'embed': what its embed shows — pages, visuals with their fields, filters (a slicer's selection when read is a filter named 'slicer'), no formats, bookmarks or report measures.",
    columns: { dataset_id: "its semantic model (dataset row)", format: "PBIR, or PBIR-Legacy (old format)", theme: "the theme's name", url: "its Power BI link" },
  },
  page: {
    group: "reports",
    table: "A page of a report. Size in pixels.",
    columns: { name: "Power BI's id of the page (links, bookmarks, a trainer file's page)", display_option: "FitToPage, FitToWidth or ActualSize", page_type: "Tooltip or Drillthrough when it is one" },
  },
  visual: {
    group: "reports",
    table:
      "A visual on a page: its type, place (pixels from the top-left of the page; z: layer, higher is above), title. Its fields: visual_field; its look: visual_property; its own filters: filter. Types: clusteredColumnChart, clusteredBarChart, lineChart, areaChart, lineClusteredColumnComboChart, pieChart, donutChart, tableEx (table), pivotTable (matrix), card, cardVisual (new card), multiRowCard, kpi, gauge, slicer, textbox, shape, image, actionButton (button), group (a group of visuals: visual.group_name of its members = its name)…",
    columns: {
      name: "Power BI's id of the visual",
      sort: "its sort: \"[Revenue] desc\" or \"'Date'[Month] asc\" (several: comma separated)",
      text: "a textbox's text (one paragraph per line)",
      group_name: "the name of the group visual it is in",
    },
  },
  visual_field: {
    group: "reports",
    table:
      "A field of a visual in a data role (visual_role lists each type's roles: Category, Y, Series, Values, Rows, Columns, Tooltips…), ordered by position.",
    columns: { field: "'Table'[Column], [Measure] (model or report measure), or an aggregated column: Sum('Sales'[Amount]) (Sum, Avg, Count, Min, Max, CountNonNull)", display_name: "the name shown instead of the field's", active: "0: a drill level not shown" },
  },
  visual_property: {
    group: "reports",
    table:
      "One format setting of a visual: object.property = value, for a selector. Conditional formatting: value \"=[Color measure]\" (a measure returning a color such as \"#2E7D32\": a report_measure with data_type 'text').",
    columns: {
      container: "frame (title, subTitle, background, border, dropShadow, visualHeader… around the visual) or visual (labels, dataPoint, legend, categoryAxis, valueAxis, columnFormatting, values, general…)",
      selector: "empty: the whole visual; \"[Measure]\": one series/measure; a value such as \"France\": one category/series value; \"default\", \"hover\", \"press\", \"selected\": a state of a button or shape; \"rows:[Measure]\": row by row (conditional colors of a table)",
      value: "16, true, #203247, a text, \"=[Measure]\" (from a measure), or a Power BI expression as JSON",
    },
  },
  page_property: { group: "reports", table: "A format setting of a page: background (color, transparency, image), outspace (wallpaper), displayArea…, as visual_property." },
  filter: {
    group: "reports",
    table: "A filter of the report (page_id and visual_id empty), of a page (visual_id empty) or of a visual.",
    columns: {
      field: "'Table'[Column] or [Measure]",
      operator: "in, not in, =, <>, >, >=, <, <=, between, contains, not contains, starts with, is blank, is not blank, top, bottom, custom",
      values: "JSON list: [\"France\",\"Italy\"]; between: [min, max]; top/bottom: [count, \"[Measure]\"]; custom: a filter these columns cannot say (kept as is)",
      single: "1: a single selection only",
    },
  },
  bookmark: {
    group: "reports",
    table:
      "A bookmark: the page it shows and the visuals it hides. A button goes to it with an actionButton visual and visual_property rows (visual, visualLink, show = true), (visual, visualLink, type = 'Bookmark'), (visual, visualLink, bookmark = its name).",
    columns: { hidden_visuals: "visual names it hides, comma separated", visuals: "the only visuals it acts on (empty: all)", apply_data: "it restores filters and slicers", apply_display: "it restores what is shown or hidden", apply_page: "it opens its page", group_name: "its bookmark group" },
  },
  report_measure: { group: "reports", table: "A DAX measure kept in the report (the model is never changed). Test its DAX with run_dax first.", columns: { data_type: "number or text (a color measure for conditional formatting is text)", table_name: "the model table it is shown under" } },

  layout: {
    group: "presentations",
    table: "A slide layout of the Library (the look): elements placed in inches bound to the slide's content (slots). A presentation names it with `template: L<id>` (or its key). Built-in and public layouts are read only. A layout made for one presentation is a JSON file of its -layout folder instead (copy_layout).",
    columns: { look: "what it looks like, for you (you cannot see it: get_slide_screenshot shows it)", example: "an example slide markdown using it" },
  },
  layout_element: {
    group: "presentations",
    table:
      "An element of a layout, in inches on a 13.333 × 7.5 slide, drawn in position order: text, shape, image, powerbi (the Power BI views' slot), table, items (repeated: its child elements, parent_id = it, are drawn once per item of the slide, placed by options.direction / gap). `slot`: the content it shows — title, subtitle, body, image, powerbi, table, items, a field key, or for an item's children value, label, text, index, title, body.",
    columns: {
      text: "a fixed text (when no slot)",
      src: "a picture link (image)",
      shape: "rect, roundRect, ellipse, line…",
      show_when: "drawn only when this slot / field is filled",
      show_unless: "drawn only when it is empty",
      options: "JSON of the rarer settings: line {color,width}, radius, shadow, bullets, columns, gap, direction (row/column), max, upper, lineHeight, padding…",
    },
  },

  conversation: { group: "conversations", table: "A conversation with an assistant (this one included). " },
  message: { group: "conversations", table: "A message of a conversation (read only)." },
  document: { group: "conversations", table: "A file attached in a conversation." },
  resource: {
    group: "resources",
    table:
      "A document (SharePoint / OneDrive: Word, PDF, Excel, PowerPoint…) read as markdown: the team's documentation, project notes, definitions. Never SELECT its markdown: search_documents finds the passages that matter (keywords), read_document reads a document part by part (part 1 has the outline). Search them before saying something is not documented.",
    columns: { characters: "the markdown's length", error: "why it could not be read" },
  },

  messenger: { group: "Teams assistants", table: "An assistant answering in Teams chats as its owner.", columns: { mode: "all, relevant or mentions", audience: "all or self" } },
  messenger_chat: { group: "Teams assistants", table: "A Teams chat an assistant watches." },
  messenger_item: { group: "Teams assistants", table: "A report, model or resource an assistant works with (kind report / dataset / resource, item_id)." },

  visual_role: { group: "reference", table: "The data roles of each visual type, in order (visual_field.role)." },
  format_catalog: { group: "reference", table: "Power BI's format settings: for each visual type, its objects and properties and the value each takes (color, boolean, number, integer, text, or a|b|c). Look here before writing objects in a visual.json." },
};

/** How the AI uses SQL (in every system prompt). */
export const SQL_RULES = `The Library (tool sql, a SQLite database, read only except the user's own layouts):
- Send several SELECTs in one call. Select only the columns you need and filter with WHERE (results show 200 rows; long cells are cut, except a single row which is shown whole — a document's markdown excepted: read_document).
- Fields are 'Table'[Column] and [Measure]: names are exact (look them up in model_column / measure: case and spaces matter). JSON lists are text: '["France","Italy"]'. Booleans are 0 / 1.
- describe_tables gives the columns of tables you have not seen yet. undo_sql puts back a change of layouts.`;
