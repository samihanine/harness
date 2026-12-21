/**
 * The app's state, in one SQLite database (.local/assistant.db), with drizzle. Everything the screens work on is
 * here as typed rows: the library (semantic models, reports, layouts, resources), each user's work (Builder reports,
 * presentations, analyses, Teams assistants), the conversations. Files (.pbix, .pptx, .xlsx, PDF) are generated from
 * these rows. The AI reads and writes them in SQL (server/db/sql.ts): column names are its vocabulary, so they say
 * plainly what they hold. Descriptions given to the AI: src/prompts/tables.ts.
 *
 * Visibility: rows with `owner_id` belong to a user; library items with `public` = 1 are seen (read only) by everyone.
 */
import { sql } from "drizzle-orm";
import { check, index, integer, primaryKey, real, sqliteTable, text, uniqueIndex } from "drizzle-orm/sqlite-core";

const id = () => integer("id").primaryKey({ autoIncrement: true });
const created = () => text("created_at").notNull().default(sql`CURRENT_TIMESTAMP`);
const updated = () => text("updated_at").notNull().default(sql`CURRENT_TIMESTAMP`);
const owner = () => integer("owner_id").references(() => user.id, { onDelete: "cascade" });
const flag = (name: string) => integer(name, { mode: "boolean" });
/** A list of values written as JSON text (`["2024","2025"]`): filter values, the few lists the rows keep. */
const list = (name: string) => text(name);
const oneOf = (column: string, values: readonly string[]) => sql.raw(`${column} IS NULL OR ${column} IN (${values.map((v) => `'${v}'`).join(", ")})`);

/* ------------------------------------ Users ------------------------------------ */

/** A person signed in with Microsoft (their account, the same in Power BI, Graph, Teams). */
export const user = sqliteTable("user", {
  id: id(),
  account: text("account").notNull().unique(),
  name: text("name"),
  created_at: created(),
});

/** A browser's session (cookie), bound to a user once signed in. */
export const session = sqliteTable("session", {
  id: text("id").primaryKey(),
  user_id: integer("user_id").references(() => user.id, { onDelete: "cascade" }),
  created_at: created(),
  last_at: text("last_at"),
});

/** The user's Microsoft refresh token (never shown to the AI). */
export const ms_token = sqliteTable("ms_token", {
  user_id: integer("user_id").primaryKey().references(() => user.id, { onDelete: "cascade" }),
  refresh_token: text("refresh_token").notNull(),
  updated_at: updated(),
});

/* ------------------------------ Semantic models (TMDL) ------------------------------ */

export const dataset = sqliteTable(
  "dataset",
  {
    id: id(),
    name: text("name").notNull(),
    description: text("description"),
    /** The Power BI link it was added with. */
    url: text("url"),
    pbi_id: text("pbi_id").notNull(),
    workspace_id: text("workspace_id"),
    app_id: text("app_id"),
    /** How it was read: "tmdl" (full definition: write access) or "info" (DAX INFO functions: Build permission). */
    source: text("source"),
    warnings: text("warnings"),
    owner_id: owner(),
    public: flag("public").notNull().default(true),
    refreshed_at: text("refreshed_at"),
    created_at: created(),
  },
  (t) => [index("dataset_pbi").on(t.pbi_id), check("dataset_source", oneOf("source", ["tmdl", "info"]))],
);

export const model_table = sqliteTable(
  "model_table",
  {
    id: id(),
    dataset_id: integer("dataset_id").notNull().references(() => dataset.id, { onDelete: "cascade" }),
    name: text("name").notNull(),
    description: text("description"),
    hidden: flag("hidden").notNull().default(false),
    /** "date", "calculated", "parameter", "calculation group" or empty (a plain table). */
    kind: text("kind"),
    row_count: integer("row_count"),
    /** Calculation items, source query or calculated table's DAX (short). */
    expression: text("expression"),
  },
  (t) => [index("model_table_dataset").on(t.dataset_id)],
);

export const model_column = sqliteTable(
  "model_column",
  {
    id: id(),
    dataset_id: integer("dataset_id").notNull().references(() => dataset.id, { onDelete: "cascade" }),
    table_id: integer("table_id").notNull().references(() => model_table.id, { onDelete: "cascade" }),
    table_name: text("table_name").notNull(),
    name: text("name").notNull(),
    data_type: text("data_type"),
    description: text("description"),
    hidden: flag("hidden").notNull().default(false),
    format: text("format"),
    /** A calculated column's DAX. */
    expression: text("expression"),
    category: text("category"),
    sort_by: text("sort_by"),
    /** Examples of its values (distinct texts, or the range of numbers and dates). */
    sample_values: text("sample_values"),
  },
  (t) => [index("model_column_table").on(t.table_id), index("model_column_dataset").on(t.dataset_id)],
);

export const measure = sqliteTable(
  "measure",
  {
    id: id(),
    dataset_id: integer("dataset_id").notNull().references(() => dataset.id, { onDelete: "cascade" }),
    table_id: integer("table_id").notNull().references(() => model_table.id, { onDelete: "cascade" }),
    table_name: text("table_name").notNull(),
    name: text("name").notNull(),
    expression: text("expression"),
    format: text("format"),
    description: text("description"),
    folder: text("folder"),
    hidden: flag("hidden").notNull().default(false),
    /** Its value over all the data, when profiled. */
    total: text("total"),
  },
  (t) => [index("measure_table").on(t.table_id), index("measure_dataset").on(t.dataset_id)],
);

export const relationship = sqliteTable(
  "relationship",
  {
    id: id(),
    dataset_id: integer("dataset_id").notNull().references(() => dataset.id, { onDelete: "cascade" }),
    from_table: text("from_table").notNull(),
    from_column: text("from_column").notNull(),
    to_table: text("to_table").notNull(),
    to_column: text("to_column").notNull(),
    /** "many-to-one", "one-to-one", "many-to-many"… */
    cardinality: text("cardinality"),
    both_directions: flag("both_directions").notNull().default(false),
    active: flag("active").notNull().default(true),
  },
  (t) => [index("relationship_dataset").on(t.dataset_id)],
);

export const hierarchy = sqliteTable("hierarchy", {
  id: id(),
  dataset_id: integer("dataset_id").notNull().references(() => dataset.id, { onDelete: "cascade" }),
  table_id: integer("table_id").notNull().references(() => model_table.id, { onDelete: "cascade" }),
  table_name: text("table_name").notNull(),
  name: text("name").notNull(),
  /** Its levels' columns, in order, comma separated. */
  levels: text("levels"),
});

/* ------------------------------------ Reports (PBIR) ------------------------------------ */

/**
 * A report. `detail`: "definition" when its PBIR is read (pages, visuals with fields, formats, filters, bookmarks:
 * everything), "embed" when only an embed could read it (pages and visuals, no fields nor format: view only).
 * `kind`: "library" (added by link, read only), "pbix" (a Builder report: a PBIR folder — `folder` — whose JSON files
 * the AI changes; its preview is a private copy in the user's My workspace, `pbi_id`).
 */
export const report = sqliteTable(
  "report",
  {
    id: id(),
    name: text("name").notNull(),
    description: text("description"),
    url: text("url"),
    kind: text("kind").notNull().default("library"),
    detail: text("detail").notNull().default("embed"),
    /** "PBIR" or "PBIR-Legacy" (the old format, shown as PBIR and written back). */
    format: text("format"),
    pbi_id: text("pbi_id"),
    workspace_id: text("workspace_id"),
    app_id: text("app_id"),
    dataset_id: integer("dataset_id").references(() => dataset.id, { onDelete: "set null" }),
    pbi_dataset_id: text("pbi_dataset_id"),
    pbi_dataset_workspace_id: text("pbi_dataset_workspace_id"),
    /** Builder: the dropped .pbix (the file the download is made from) and whether its model is live-connected. */
    file_id: text("file_id"),
    live: flag("live"),
    theme: text("theme"),
    /** Builder: the report's PBIR folder — its name on the user's computer (`folder_place` "browser": the screen holds the access), or its path on the server ("server": made by a Teams assistant). */
    folder: text("folder"),
    folder_place: text("folder_place"),
    owner_id: owner(),
    public: flag("public").notNull().default(true),
    refreshed_at: text("refreshed_at"),
    created_at: created(),
    updated_at: updated(),
  },
  (t) => [check("report_kind", oneOf("kind", ["library", "pbix"])), check("report_detail", oneOf("detail", ["definition", "embed"])), index("report_pbi").on(t.pbi_id)],
);

/** The definition's files that pages and visuals do not hold (report.json settings, theme, pictures…): kept whole, never shown. */
export const report_part = sqliteTable(
  "report_part",
  {
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    path: text("path").notNull(),
    payload: text("payload").notNull(),
  },
  (t) => [primaryKey({ columns: [t.report_id, t.path] })],
);

export const page = sqliteTable(
  "page",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    /** Power BI's id of the page (in links: …/reports/<report>/<name>): given when the page is added. */
    name: text("name").notNull().default(sql`(lower(hex(randomblob(10))))`),
    display_name: text("display_name").notNull(),
    position: integer("position").notNull().default(0),
    width: integer("width").notNull().default(1280),
    height: integer("height").notNull().default(720),
    hidden: flag("hidden").notNull().default(false),
    /** "FitToPage", "FitToWidth", "ActualSize". */
    display_option: text("display_option"),
    /** Tooltip / drillthrough page type, when it is one. */
    page_type: text("page_type"),
    /** What the page's JSON holds beyond these columns (kept as is). */
    raw: text("raw"),
  },
  (t) => [index("page_report").on(t.report_id), uniqueIndex("page_name").on(t.report_id, t.name)],
);

export const visual = sqliteTable(
  "visual",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    page_id: integer("page_id").notNull().references(() => page.id, { onDelete: "cascade" }),
    /** Power BI's id of the visual (made when it is added). */
    name: text("name").default(sql`(lower(hex(randomblob(10))))`),
    /** lineChart, clusteredColumnChart, tableEx, pivotTable, card, cardVisual, slicer, textbox, shape, image, actionButton… "group" for a group. */
    type: text("type").notNull(),
    title: text("title"),
    x: real("x").notNull().default(0),
    y: real("y").notNull().default(0),
    z: integer("z").notNull().default(0),
    width: real("width").notNull().default(400),
    height: real("height").notNull().default(250),
    tab_order: integer("tab_order"),
    hidden: flag("hidden").notNull().default(false),
    /** The group it is in (a visual name of type "group"). */
    group_name: text("group_name"),
    /** Its sort: fields with a direction, e.g. "[Revenue] desc" or "'Date'[Month] asc". */
    sort: text("sort"),
    /** textbox: its text (one paragraph per line; formatting by visual_property general.paragraphs when needed). */
    text: text("text"),
    raw: text("raw"),
  },
  (t) => [index("visual_page").on(t.page_id), index("visual_report").on(t.report_id)],
);

/** A field of a visual in one of its roles (Category, Y, Values, Rows, Columns, Series, Tooltips…). */
export const visual_field = sqliteTable(
  "visual_field",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    visual_id: integer("visual_id").notNull().references(() => visual.id, { onDelete: "cascade" }),
    role: text("role").notNull(),
    position: integer("position").notNull().default(0),
    /** 'Table'[Column], [Measure], or an aggregated column: Sum('Sales'[Amount]) (sum, avg, count, min, max, countnonnull). */
    field: text("field").notNull(),
    /** The name shown instead of the field's (renamed in the visual). */
    display_name: text("display_name"),
    /** A drill level not shown (0) in a hierarchy of fields. */
    active: flag("active"),
    raw: text("raw"),
  },
  (t) => [index("visual_field_visual").on(t.visual_id), index("visual_field_report").on(t.report_id)],
);

/**
 * One format property of a visual: `object` (title, labels, dataPoint, legend, background, columnFormatting…) and its
 * `property` (fontSize, color, show…), for a `selector` (none: the whole visual; "[Measure]": one series; "East": one
 * value of its category or series; "default": a button's or shape's default state; "rows:[Measure]": row by row).
 * `value`: 16, true, #203247, a text, a measure giving the value (conditional formatting: "=[Color measure]"), or a
 * Power BI expression as JSON. `container`: "frame" (title, background, border, shadow… around the visual) or "visual".
 */
export const visual_property = sqliteTable(
  "visual_property",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    visual_id: integer("visual_id").notNull().references(() => visual.id, { onDelete: "cascade" }),
    container: text("container").notNull().default("visual"),
    object: text("object").notNull(),
    selector: text("selector"),
    property: text("property").notNull(),
    value: text("value"),
  },
  (t) => [index("visual_property_visual").on(t.visual_id), index("visual_property_report").on(t.report_id), check("visual_property_container", oneOf("container", ["visual", "frame"]))],
);

/** A format property of a page (background color, wallpaper — "outspace" —, display area…), as visual_property. */
export const page_property = sqliteTable(
  "page_property",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    page_id: integer("page_id").notNull().references(() => page.id, { onDelete: "cascade" }),
    object: text("object").notNull(),
    selector: text("selector"),
    property: text("property").notNull(),
    value: text("value"),
  },
  (t) => [index("page_property_page").on(t.page_id)],
);

/**
 * A filter of the report (page_id empty), of a page (visual_id empty) or of a visual. `operator`: in, not in, =, <>, >,
 * >=, <, <=, between, contains, not contains, starts with, is blank, is not blank, top, bottom, relative, custom.
 * `values`: JSON list (["France","Italy"]; between: [min, max]; top: [count, "[Measure]"]; relative: ["last", 3, "months"]).
 * "custom" is a filter these columns cannot say (kept as is: its description is in `values`).
 */
export const filter = sqliteTable(
  "filter",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    page_id: integer("page_id").references(() => page.id, { onDelete: "cascade" }),
    visual_id: integer("visual_id").references(() => visual.id, { onDelete: "cascade" }),
    name: text("name"),
    field: text("field").notNull(),
    operator: text("operator").notNull().default("in"),
    values: list("values"),
    hidden: flag("hidden").notNull().default(false),
    locked: flag("locked").notNull().default(false),
    /** Requires a single selection (a slicer-like filter card). */
    single: flag("single"),
    raw: text("raw"),
  },
  (t) => [index("filter_report").on(t.report_id)],
);

/**
 * A bookmark: a page (`page_name`), the visuals it hides (`hidden_visuals`: names, comma separated) and, when it applies
 * data, the filters and slicers saved with it (kept as is). `visuals`: the only visuals it acts on (empty: all).
 * Buttons go to a bookmark with an actionButton whose visual_property visualLink.type = Bookmark, bookmark = its name.
 */
export const bookmark = sqliteTable(
  "bookmark",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    name: text("name").default(sql`(lower(hex(randomblob(10))))`),
    display_name: text("display_name").notNull(),
    position: integer("position").notNull().default(0),
    /** A bookmark group (shown as a folder) it is in. */
    group_name: text("group_name"),
    page_name: text("page_name"),
    hidden_visuals: text("hidden_visuals"),
    visuals: text("visuals"),
    apply_data: flag("apply_data").notNull().default(true),
    apply_display: flag("apply_display").notNull().default(true),
    apply_page: flag("apply_page").notNull().default(true),
    raw: text("raw"),
  },
  (t) => [index("bookmark_report").on(t.report_id)],
);

/** A DAX measure kept in the report (not in the model: the Build permission is enough). */
export const report_measure = sqliteTable(
  "report_measure",
  {
    id: id(),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    table_name: text("table_name").notNull(),
    name: text("name").notNull(),
    expression: text("expression").notNull(),
    /** "number" or "text" (a measure returning a color for conditional formatting is text). */
    data_type: text("data_type").notNull().default("number"),
    format: text("format"),
    description: text("description"),
  },
  (t) => [index("report_measure_report").on(t.report_id), check("report_measure_type", oneOf("data_type", ["number", "text"]))],
);

/* --------------------------------- What the user sees (state) --------------------------------- */

/** The view of a report in a conversation (Trainer): its page, its slicers and filters. The screen applies a change. */
export const report_state = sqliteTable("report_state", {
  conversation_id: text("conversation_id").primaryKey().references(() => conversation.id, { onDelete: "cascade" }),
  report_id: integer("report_id").references(() => report.id, { onDelete: "cascade" }),
  page_name: text("page_name"),
  /** The whole view as Power BI keeps it (a bookmark state): never written by the AI. */
  bookmark: text("bookmark"),
  updated_at: updated(),
});

/** A slicer's selection (`visual_name` set) or a report / page filter (`scope`) of a conversation's view. */
export const report_state_filter = sqliteTable(
  "report_state_filter",
  {
    id: id(),
    conversation_id: text("conversation_id").notNull().references(() => conversation.id, { onDelete: "cascade" }),
    /** "slicer", "page" or "report". */
    scope: text("scope").notNull(),
    visual_name: text("visual_name"),
    field: text("field").notNull(),
    operator: text("operator").notNull().default("in"),
    values: list("values"),
  },
  (t) => [index("report_state_filter_conversation").on(t.conversation_id), check("report_state_filter_scope", oneOf("scope", ["slicer", "page", "report"]))],
);

/** The presentation and slide a conversation looks at (Presenter). */
export const presentation_state = sqliteTable("presentation_state", {
  conversation_id: text("conversation_id").primaryKey().references(() => conversation.id, { onDelete: "cascade" }),
  presentation_id: integer("presentation_id").references(() => presentation.id, { onDelete: "cascade" }),
  slide_id: integer("slide_id").references(() => slide.id, { onDelete: "set null" }),
  layout_id: integer("layout_id").references(() => layout.id, { onDelete: "set null" }),
});

/** The analysis and table a conversation looks at (Data Scientist). */
export const analysis_state = sqliteTable("analysis_state", {
  conversation_id: text("conversation_id").primaryKey().references(() => conversation.id, { onDelete: "cascade" }),
  analysis_id: integer("analysis_id").references(() => analysis.id, { onDelete: "cascade" }),
  table_id: integer("table_id").references(() => analysis_table.id, { onDelete: "set null" }),
});

/* ------------------------------------ Presentations (PPTX) ------------------------------------ */

export const presentation = sqliteTable("presentation", {
  id: id(),
  title: text("title").notNull(),
  description: text("description"),
  owner_id: owner(),
  created_at: created(),
  updated_at: updated(),
});

/**
 * A slide: its layout and its content in markdown — `# Title`, `## Subtitle`, text and bullets, `![](picture)`, a table,
 * items (`**Value** label`, or `### Heading` sections), Power BI links filling the layout's powerbi slot, notes after
 * `Notes:`. Power BI visuals placed freely, each with its own page and filters: slide_visual.
 */
export const slide = sqliteTable(
  "slide",
  {
    id: id(),
    presentation_id: integer("presentation_id").notNull().references(() => presentation.id, { onDelete: "cascade" }),
    position: integer("position").notNull().default(0),
    layout_id: integer("layout_id").references(() => layout.id, { onDelete: "set null" }),
    markdown: text("markdown").notNull().default(""),
    /** `key: value` lines of the slide (the layout's own fields: tone, label…), one per line. */
    fields: text("fields"),
    hidden: flag("hidden").notNull().default(false),
  },
  (t) => [index("slide_presentation").on(t.presentation_id)],
);

/**
 * A Power BI view on a slide: a report's page or one visual, at a place in inches (slide 13.333 × 7.5), or filling a
 * slot of the layout (`slot`, e.g. "powerbi"). Each has its own filters (slide_visual_filter): several views of
 * different pages and filters on one slide.
 */
export const slide_visual = sqliteTable(
  "slide_visual",
  {
    id: id(),
    presentation_id: integer("presentation_id").notNull().references(() => presentation.id, { onDelete: "cascade" }),
    slide_id: integer("slide_id").notNull().references(() => slide.id, { onDelete: "cascade" }),
    report_id: integer("report_id").notNull().references(() => report.id, { onDelete: "cascade" }),
    page_name: text("page_name"),
    /** A visual of the page (its name); empty: the whole page. */
    visual_name: text("visual_name"),
    slot: text("slot"),
    x: real("x"),
    y: real("y"),
    w: real("w"),
    h: real("h"),
    position: integer("position").notNull().default(0),
  },
  (t) => [index("slide_visual_slide").on(t.slide_id)],
);

export const slide_visual_filter = sqliteTable(
  "slide_visual_filter",
  {
    id: id(),
    presentation_id: integer("presentation_id").notNull().references(() => presentation.id, { onDelete: "cascade" }),
    slide_visual_id: integer("slide_visual_id").notNull().references(() => slide_visual.id, { onDelete: "cascade" }),
    field: text("field").notNull(),
    operator: text("operator").notNull().default("in"),
    values: list("values"),
  },
  (t) => [index("slide_visual_filter_visual").on(t.slide_visual_id)],
);

/** A slide layout (the look): elements placed in inches, bound to the content's slots. */
export const layout = sqliteTable("layout", {
  id: id(),
  /** Its short name, used by slides and in markdown (`template: <key>`). */
  key: text("key").notNull(),
  name: text("name").notNull(),
  description: text("description"),
  /** What it looks like (shapes, places, colors), for an assistant that cannot see it. */
  look: text("look"),
  example: text("example"),
  background: text("background"),
  favorite: flag("favorite").notNull().default(false),
  builtin: flag("builtin").notNull().default(false),
  owner_id: owner(),
  public: flag("public").notNull().default(true),
  /** The presentation it was made for (shown first there); none for the shared ones. */
  presentation_id: integer("presentation_id").references(() => presentation.id, { onDelete: "set null" }),
  created_at: created(),
});

/**
 * An element of a layout: text, shape, image, powerbi, view, table or items (repeated: `parent_id` elements are drawn
 * once per item). Box in inches; `slot` binds it to the content (title, subtitle, body, image, powerbi, items, a field…).
 * Text style in its columns; the rarer options (line, radius, shadow, bullets, columns, gap…) in `options` (JSON).
 */
export const layout_element = sqliteTable(
  "layout_element",
  {
    id: id(),
    layout_id: integer("layout_id").notNull().references(() => layout.id, { onDelete: "cascade" }),
    parent_id: integer("parent_id"),
    position: integer("position").notNull().default(0),
    type: text("type").notNull(),
    x: real("x").notNull().default(0),
    y: real("y").notNull().default(0),
    w: real("w").notNull().default(1),
    h: real("h").notNull().default(1),
    slot: text("slot"),
    text: text("text"),
    src: text("src"),
    fill: text("fill"),
    shape: text("shape"),
    font: text("font"),
    size: real("size"),
    color: text("color"),
    bold: flag("bold"),
    italic: flag("italic"),
    align: text("align"),
    valign: text("valign"),
    /** Drawn only when the slot / field is filled (`when`) or empty (`not`). */
    show_when: text("show_when"),
    show_unless: text("show_unless"),
    options: text("options"),
  },
  (t) => [index("layout_element_layout").on(t.layout_id), check("layout_element_type", oneOf("type", ["text", "shape", "image", "powerbi", "view", "table", "items"]))],
);

/* ------------------------------------ Workbooks (Excel screen) ------------------------------------ */

/**
 * An Excel workbook the user uploaded (or the assistant made), changed freely by the assistant (data, structure,
 * formats): the file itself is kept on the server (.local/workbooks/<id>/), with its earlier versions for undo.
 */
export const workbook = sqliteTable("workbook", {
  id: id(),
  name: text("name").notNull(),
  description: text("description"),
  /** Its sheets' names, in order (JSON), as of the last change. */
  sheets: text("sheets"),
  size: integer("size"),
  /** Each change makes a new version (the screen shows it again; undo goes back one). */
  version: integer("version").notNull().default(0),
  owner_id: owner(),
  created_at: created(),
  updated_at: updated(),
});

/* ------------------------------------ Analyses (XLSX) ------------------------------------ */

export const analysis = sqliteTable("analysis", {
  id: id(),
  title: text("title").notNull(),
  description: text("description"),
  owner_id: owner(),
  created_at: created(),
  updated_at: updated(),
});

/** What an analysis's tables are computed from: a semantic model, or an uploaded Excel / CSV sheet (a SQL table `raw_table`). */
export const source = sqliteTable(
  "source",
  {
    id: id(),
    analysis_id: integer("analysis_id").notNull().references(() => analysis.id, { onDelete: "cascade" }),
    type: text("type").notNull(),
    name: text("name").notNull(),
    dataset_id: integer("dataset_id").references(() => dataset.id, { onDelete: "cascade" }),
    file_id: text("file_id"),
    sheet: text("sheet"),
    raw_table: text("raw_table"),
    row_count: integer("row_count"),
    /** The raw table's columns and their types (name type, comma separated). */
    columns: text("columns"),
  },
  (t) => [index("source_analysis").on(t.analysis_id), check("source_type", oneOf("type", ["semantic_model", "raw_data"]))],
);

/**
 * A table of an analysis, computed from its source: its columns (analysis_column) grouped and summed like a Power BI
 * table, its filters, its sort and its first rows (`top`). `query`: a DAX query (model) or SELECT (raw data) used
 * instead of the columns, for what they cannot say.
 */
export const analysis_table = sqliteTable(
  "analysis_table",
  {
    id: id(),
    analysis_id: integer("analysis_id").notNull().references(() => analysis.id, { onDelete: "cascade" }),
    source_id: integer("source_id").references(() => source.id, { onDelete: "set null" }),
    name: text("name").notNull(),
    position: integer("position").notNull().default(0),
    description: text("description"),
    /** Its sort: a column's name and a direction, e.g. "Revenue desc". */
    sort: text("sort"),
    top: integer("top"),
    totals: flag("totals").notNull().default(true),
    query: text("query"),
  },
  (t) => [index("analysis_table_analysis").on(t.analysis_id)],
);

/**
 * A column of an analysis table. `kind`: "group" (rows: a model column 'Date'[Year], or a raw column) or "value" (a
 * measure [Revenue], an aggregated column Sum('Sales'[Amount]) — on raw data a SQL aggregate sum("Amount") —, or a
 * DAX / SQL expression). `format`: "#,0", "0.0%", "yyyy-mm-dd"…
 */
export const analysis_column = sqliteTable(
  "analysis_column",
  {
    id: id(),
    analysis_id: integer("analysis_id").notNull().references(() => analysis.id, { onDelete: "cascade" }),
    table_id: integer("table_id").notNull().references(() => analysis_table.id, { onDelete: "cascade" }),
    name: text("name").notNull(),
    position: integer("position").notNull().default(0),
    kind: text("kind").notNull().default("group"),
    expression: text("expression").notNull(),
    format: text("format"),
    width: real("width"),
  },
  (t) => [index("analysis_column_table").on(t.table_id), check("analysis_column_kind", oneOf("kind", ["group", "value"]))],
);

/** A filter of an analysis table (as filter: field, operator, values). */
export const analysis_filter = sqliteTable(
  "analysis_filter",
  {
    id: id(),
    analysis_id: integer("analysis_id").notNull().references(() => analysis.id, { onDelete: "cascade" }),
    table_id: integer("table_id").notNull().references(() => analysis_table.id, { onDelete: "cascade" }),
    field: text("field").notNull(),
    operator: text("operator").notNull().default("in"),
    values: list("values"),
  },
  (t) => [index("analysis_filter_table").on(t.table_id)],
);

/**
 * A conditional format of a column: `rule` "greater", "less", "between", "equal", "text" (contains), "color_scale",
 * "data_bar"; `value1` / `value2` its limits; the look: fill, font_color, bold.
 */
export const analysis_format = sqliteTable(
  "analysis_format",
  {
    id: id(),
    analysis_id: integer("analysis_id").notNull().references(() => analysis.id, { onDelete: "cascade" }),
    table_id: integer("table_id").notNull().references(() => analysis_table.id, { onDelete: "cascade" }),
    column_name: text("column_name").notNull(),
    rule: text("rule").notNull(),
    value1: text("value1"),
    value2: text("value2"),
    fill: text("fill"),
    font_color: text("font_color"),
    bold: flag("bold"),
  },
  (t) => [check("analysis_format_rule", oneOf("rule", ["greater", "less", "between", "equal", "text", "color_scale", "data_bar"]))],
);

/* ------------------------------------ Conversations ------------------------------------ */

export const conversation = sqliteTable(
  "conversation",
  {
    id: text("id").primaryKey(),
    owner_id: owner(),
    screen: text("screen").notNull(),
    /** What it is about: "report", "presentation", "analysis", "messenger" and its id. */
    item_kind: text("item_kind"),
    item_id: text("item_id"),
    title: text("title").notNull(),
    rating: text("rating"),
    comment: text("comment"),
    /** The report's view when it last answered (a bookmark state), shown again when it is opened. */
    view: text("view"),
    /** Library items it may read but not change (inspiration), as "report:12, presentation:3" (Builder references…). */
    inspirations: text("inspirations"),
    /** Resources chosen in the chat (ids, comma separated): given whole at its start. */
    resources: text("resources"),
    /** Elements it created (a Teams answer's documents), as "report:3, analysis:5": it may change them again. */
    created: text("created"),
    /** The general chat's viewer: its tabs and the one shown (JSON, shared/tabs.ts), kept when it is opened again. */
    tabs: text("tabs"),
    created_at: created(),
    updated_at: updated(),
  },
  (t) => [index("conversation_owner").on(t.owner_id)],
);

/** A message of a conversation: the user's, or the assistant's with its tool steps and questions (`data`, JSON). */
export const message = sqliteTable(
  "message",
  {
    id: id(),
    conversation_id: text("conversation_id").notNull().references(() => conversation.id, { onDelete: "cascade" }),
    position: integer("position").notNull(),
    role: text("role").notNull(),
    text: text("text").notNull().default(""),
    data: text("data"),
  },
  (t) => [index("message_conversation").on(t.conversation_id)],
);

/** A file attached in a conversation (a picture, a PowerPoint, an Excel file…). */
export const document = sqliteTable("document", {
  id: id(),
  conversation_id: text("conversation_id").references(() => conversation.id, { onDelete: "cascade" }),
  owner_id: owner(),
  type: text("type"),
  name: text("name").notNull(),
  file_id: text("file_id").notNull(),
  size: integer("size"),
  created_at: created(),
});

/**
 * A document of SharePoint / OneDrive (pdf, docx, xlsx, pptx, csv, txt, md…) given by its link, read as markdown for
 * the AI. Added from a folder's link: each of its files (`folder_url`). Refreshed on demand.
 */
export const resource = sqliteTable(
  "resource",
  {
    id: id(),
    name: text("name").notNull(),
    type: text("type"),
    description: text("description"),
    url: text("url").notNull(),
    folder_url: text("folder_url"),
    drive_id: text("drive_id"),
    item_id: text("item_id"),
    markdown: text("markdown"),
    characters: integer("characters"),
    modified_at: text("modified_at"),
    last_refresh: text("last_refresh"),
    error: text("error"),
    owner_id: owner(),
    public: flag("public").notNull().default(true),
    created_at: created(),
  },
  (t) => [index("resource_item").on(t.item_id)],
);

/* ------------------------------------ Teams assistants ------------------------------------ */

/** An assistant answering in Teams chats as its owner (signed: its name), with its capabilities and hourly limit. */
export const messenger = sqliteTable("messenger", {
  id: id(),
  owner_id: owner(),
  name: text("name").notNull(),
  description: text("description"),
  instructions: text("instructions"),
  enabled: flag("enabled").notNull().default(false),
  /** "all" (every message), "relevant" (when it concerns it), "mentions" (when named). */
  mode: text("mode").notNull().default("all"),
  /** "all" (anyone in the chat) or "self" (only its owner's messages). */
  audience: text("audience").notNull().default("all"),
  max_per_hour: integer("max_per_hour").notNull().default(20),
  check_seconds: integer("check_seconds").notNull().default(8),
  can_dax: flag("can_dax").notNull().default(true),
  can_gif: flag("can_gif").notNull().default(true),
  can_excel: flag("can_excel").notNull().default(false),
  can_powerpoint: flag("can_powerpoint").notNull().default(false),
  can_powerbi: flag("can_powerbi").notNull().default(false),
  created_at: created(),
});

export const messenger_chat = sqliteTable("messenger_chat", {
  id: id(),
  messenger_id: integer("messenger_id").notNull().references(() => messenger.id, { onDelete: "cascade" }),
  chat_id: text("chat_id").notNull(),
  name: text("name"),
});

/** What a Teams assistant works with: reports, models and resources of the library. */
export const messenger_item = sqliteTable(
  "messenger_item",
  {
    messenger_id: integer("messenger_id").notNull().references(() => messenger.id, { onDelete: "cascade" }),
    kind: text("kind").notNull(),
    item_id: integer("item_id").notNull(),
  },
  (t) => [primaryKey({ columns: [t.messenger_id, t.kind, t.item_id] }), check("messenger_item_kind", oneOf("kind", ["report", "dataset", "resource"]))],
);

/* ------------------------------------ Reference (read only) ------------------------------------ */

/** The data roles of each visual type the Builder makes (Category, Y, Values…). */
export const visual_role = sqliteTable(
  "visual_role",
  {
    visual_type: text("visual_type").notNull(),
    role: text("role").notNull(),
    position: integer("position").notNull(),
  },
  (t) => [primaryKey({ columns: [t.visual_type, t.role] })],
);

/** Power BI's format catalog: each visual type's objects and properties, and the kind of value each takes. */
export const format_catalog = sqliteTable(
  "format_catalog",
  {
    visual_type: text("visual_type").notNull(),
    container: text("container").notNull(),
    object: text("object").notNull(),
    property: text("property").notNull(),
    /** color, boolean, number, integer, text, or the values allowed (a|b|c). */
    value_type: text("value_type").notNull(),
  },
  (t) => [primaryKey({ columns: [t.visual_type, t.object, t.property] })],
);

/* ------------------------------------ Changes (undo) ------------------------------------ */

/** Every row the AI changed, by batch (one sql call): what undo puts back. */
export const change = sqliteTable(
  "change",
  {
    id: id(),
    conversation_id: text("conversation_id"),
    batch: text("batch").notNull(),
    table_name: text("table_name").notNull(),
    row_id: text("row_id").notNull(),
    op: text("op").notNull(),
    before: text("before"),
    after: text("after"),
    at: created(),
  },
  (t) => [index("change_batch").on(t.batch), index("change_conversation").on(t.conversation_id)],
);
