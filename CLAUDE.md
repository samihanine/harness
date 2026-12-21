# Instructions for Claude

Assistant v3: a Bun server (`server/`) and a React app (`src/`, TanStack Router + Vite) to work on Power BI
reports, analyses linked to Power BI, and PowerPoint decks, with AI assistants that use tools. All the work is
rows of one SQLite database; the assistants read and change it with SQL; the real files are made from the rows.
Every screen is a `Workspace` (`src/components/workspace.tsx`): the assistant on the left (foldable, resizable; its
header chooses the conversation, its feedback), the screen's title and item (renamable), its tabs as
pills, its content. Screens: Chat (the general assistant, a viewer of tabs), Trainer (Report / Structure / Semantic model), Builder (a .Report folder: Report /
Files / Semantic model / References, view or edit), Data Scientist (one tab per table / Sources / DAX), Excel (an
uploaded workbook, one tab per sheet), Presenter
(Content / Layouts / Preview, a Present button), Messager (Teams assistants), Library (every table in a grid), Settings (General / AI /
Power BI / Confluence). Code layout: `docs/structure.md`.
Run with `bun dev` (app on :3300, API on :3301), check with `bun run typecheck` and `bun run test`;
`bun run build && bun run start` serves the built app and the API on one port; `bun run export:server` makes one
executable (the app, the headless browser's scripts and the template's pictures embedded).

## Architecture

- **The server holds the secrets and calls the services**: Microsoft (Power BI, Fabric, Graph — SharePoint and
  OneDrive included — one device-code sign-in per user with the Microsoft Office public client, no app registration),
  the AI, and Confluence when set up (Settings › Confluence or `CONFLUENCE_*` in .env; a Confluence link fails without). The browser only gets a Power BI token for its embeds. Two external dependencies: Microsoft and the AI
  provider. The server listens on 127.0.0.1 and refuses other origins.
- **Database** (`server/db/`): bun:sqlite + drizzle (`schema.ts`; `bun run db:generate` writes the migration, embedded
  and run at start). Several users: a session cookie is bound to a user when they sign in to Microsoft (their refresh
  token in `ms_token`); every request runs `asUser`, `currentUserId()` anywhere. Models, reports and layouts can be
  public (reusable by everyone); the rest is the owner's. Started from zero: no migration of v2 data.
- **SQL for the AI** (`server/db/sql.ts`): the `sql` tool runs several statements per call on per-user views of the
  tables; it may write only the conversation's item (and what that item owns), never the inspirations; typed columns
  and each kind's checks (`server/elements/*`: `onChange` check / apply) refuse a wrong change, which is undone whole.
  Every change is logged (`change`): `undo` takes it back with its effects. `describe_tables` gives the tables'
  columns; each message reminds the AI of its tools, its tables and what it may change.
- **LLM layer** (`server/llm/`): one message format (`types.ts`) for three providers, chosen in Settings › AI:
  `maia.ts` (the group's TrustLayer v2), `anthropic.ts` (API key, streaming, adaptive thinking, prompt caching, refusal
  fallback), `claude-code.ts` (Claude Code through the Agent SDK, its only tools the screen's, as an in-process MCP server),
  `maia-web.ts` (MAIA's web chat with tool calls emulated as JSON; the tools and instructions given again at each user
  message and every few steps, a MAIA conversation too long started again in short; MAIA's own file generation refused).
- **Agent** (`server/agent/run.ts`): one conversation per chat, append-only, kept in the database (`conversation`,
  `message`); native tool calls, pictures in and out. The first message of a conversation always gets a clarification
  question (`ask_user`) before any change, except for the Messager. Screens' prompts, tables and tools:
  `server/agent/screens.ts`, prompts in `src/prompts/`.
- **Tools**: one file per tool in `src/tools/<area>/` (zod args, description, `run` on the server). Tools that act on the
  embedded report call a browser action (`ctx.browser`, `src/tools/browser/`).
- **Seeing what the user sees**: a headless browser on the server (`server/capture/browser.ts`, Playwright with the
  installed Edge / Chrome) embeds the report with the user's view state and takes a picture.
- **Power BI Pro by default**: no Premium-only API. Model refreshes are never started by the AI. Every DAX query goes
  through `dax()` (`server/pbi/dax.ts`: row limit, timeout, queue, cache) with the limits of Settings › Power BI.

## Conventions

- Deterministic code over free generation: the AI fills rows and code writes the result (PBIR from rows:
  `server/pbi/rows.ts`, visuals `visual-spec.ts`, layout `layout.ts`, slides `server/slides/render.ts`, workbook
  `server/analysis/xlsx.ts`).
- Library (`src/routes/library.tsx`, `server/library/`): models and reports are added by their Power BI link and read
  into rows (a model's tables, columns, measures, relationships; a report's pages, visuals, fields, properties,
  filters, bookmarks); "Refresh" reads them again. Removing a report, a model or a slide removes everything under it (pages, visuals, slides' views…); only a model a report uses cannot be removed. Embed-only reports (`kind: library`, `detail: embed` when the definition cannot be read: pages, visuals, fields, filters and slicer selections from the embed) are distinguished from Builder
  reports (`kind: pbix`, folders). Resources are SharePoint / OneDrive documents or Confluence pages
  (`server/library/confluence.ts`: `/wiki/x/<code>` short links, `/pages/<id>`, `viewpage.action?pageId=`, `/display/…`;
  the page title as name) by link, converted to markdown (`server/library/markdown.ts`), one document = one row; a
  folder's link adds its direct children (no .aspx pages); several links at once, separated by commas (a progress bar); descriptions are written by people. The AI reads documents a bounded piece at a
  time (`server/library/passages.ts`): `search_documents` (keywords → best passages, 8 000 characters at most) and
  `read_document` (parts of ~6 000 characters, outline first), never their markdown through SQL; every chat reaches every
  document (a messenger's chosen ones are announced with their sections); the Library downloads a document's markdown
  (`/api/library/resources/<id>/markdown`). A tool result is cut at 30 000 characters. JSON
  export: `/api/library/export`, each table alone as JSON or CSV: `/api/db/<table>/export.json|csv`.
- Builder (`server/folders/`, `src/tools/folder/`): a report is a folder of PBIR files — a `.Report` folder of the user's
  computer (Power BI project; the browser holds the read / write access in IndexedDB, `src/features/folder/`, and the
  server reads and writes it through the screen's `folder.*` actions), or one made on the server by an assistant
  (`.local/folders/<id>/`; "Save to my computer" moves it). Report rows: `kind: pbix`, `folder`, `folder_place`; no
  structure rows. The AI works with `report_outline` (visuals' places, fields, bookmarks; folders of many files counted) → `read_report_files` (paths, folders or patterns such as `definition/pages/*/visuals/*/visual.json`, a pointer for a part: one line per file, in one call) → `write_report_files`
  (whole JSON or JSON patches, a pattern path patching every matching file, checked first: JSON, fields against the model, names, pageOrder, layout; undoable) or
  `add_report_visuals` (visual.json from a short spec), then `preview_report`. A snapshot per report reads only the
  changed files. The preview is a copy in My workspace imported from the files when their hash changed (one import at
  a time; the screen watches the folder every 3 s, so Power BI Desktop's or an editor's changes show too); Edit mode's
  save is written back into the folder; the .pbix is made from the files (their own theme kept, with the service's
  model id). The old format (report.json) is converted to PBIR on request; old .pbix rows become server folders at start.
  Checks: `folders.test.ts`, `rows.ts`, `legacy.ts`, `pbix.ts`.
- Trainer: the embedded report's view is rows (`report_state`, `server/trainer/view.ts`); a hierarchy slicer takes a tree;
  `get_visual_data` falls back to DAX when Power BI refuses the export. Figures are checked with DAX.
- Data Scientist: an analysis has sources (models, or uploaded files as `raw_<id>` tables), tables (group / value
  columns, filters, sort, totals) and conditional formats; each table is computed (DAX for a model, SQL for a file) and
  shown like a Power BI table. "Download Excel" writes a workbook whose CUBE formulas are connected to the models.
- Excel (`server/workbook/engine.ts`, `src/tools/excel/`): a workbook row (`workbook`) and its file in
  `.local/workbooks/<id>/` (with its earlier versions for `undo_excel`), uploaded on the screen or attached in the chat
  (`create_workbook`). The AI changes it freely with ExcelJS: `excel_outline` → `read_excel` (ranges, styles, find) →
  `edit_excel` (a list of operations, all or none: values and formulas, fill, sort, rows / columns / sheets with formulas
  following, merges, freeze, filters, validations, styles, widths, conditional formats). Formulas stay formulas (Excel
  computes them on opening: `fullCalcOnLoad`); the screen shows each sheet's first 300 rows × 40 columns as formatted. A
  Teams assistant with Excel edits a sent .xlsx the same way (`import_message_file` with `edit`, `attach_document`
  kind workbook). Check: `workbook.test.ts`.
- Chat (`src/routes/chat.tsx`, `src/tools/chat/`, `src/prompts/chat.ts`): the general assistant with every screen's
  tools on several documents at once (those it makes are the conversation's, `conversation.created`), answering the first
  message at once (`answersFirst`). A viewer of tabs next to it (`shared/tabs.ts`, `src/features/chat/viewer.tsx`): a
  report (live embed), a DAX query as a table or pivot, a document, a workbook, a presentation, an analysis, a file, a
  computer folder or one of its files, a note; opened and closed by the user (+, ×) or the AI (`show_tab`, `close_tabs`),
  sent with each message (`scope.viewer`) and kept in `conversation.tabs`. Files attached are read with `read_file`
  (text by parts; PDF / Word / PowerPoint / Excel as markdown; PDF pages as pictures); files sent back with
  `attach_file` (download chips under the answer). Folders of the user's computer (Folders: any folder, File System
  Access in IndexedDB, `src/features/folder/computer.ts`, `computer.*` screen actions): `list_files`, `read_file`,
  `write_file` (text, or a document of the app as its file), `open_file` (an .xlsx as a workbook to edit and write back,
  a sheet as an analysis source, a .pbix as a Builder report). Check: `chat.test.ts`.
- Presenter: the look apart from the content (`shared/slides.ts`). Layouts are rows (public, or made for a presentation:
  `presentation_id`, shown first; favorites); content is markdown per slide, edited in Content as one text (`---` between
  slides, `PUT /api/presentations/<id>/text`) (`# Title`, body, `![](…)`, `**value** label` items); several Power BI views per slide
  (`slide_visual`, each with its page, visual, position and filters in `slide_visual_filter`). The same HTML draws the app,
  the AI's pictures and the PDF; the PowerPoint is native and editable (pptxgenjs). The AI's slide pictures wait 25 s at
  most for Power BI (views still loading are grey boxes). Check: `scripts/checks/slides.ts`.
- Framed Power BI (`src/routes/iframe.powerbi.tsx`): `/iframe/powerbi?report=…&page=…[&x&y&w&h]` shows one page of a
  library report (row id or Power BI id; page name or display name) with nothing around it; x, y, w, h (page pixels)
  cut a rectangle scaled to the frame, else the whole page; not found: a grey 400×200 box.
- Messager (`server/teams/`): Teams assistants as rows (`messenger`, `messenger_chat`), each watching its chat every 4 s,
  answering or NO_REPLY, reading only, with chosen documents and models. With PowerPoint allowed, it makes decks as the Presenter does
  (its owner's layouts too, `read_powerpoint` on a deck sent in the chat). Pictures pasted in the new messages are given
  with them; files reach the chat only through `attach_document`. Check: `scripts/checks/teams-mock.ts`.
- Conversations: the item and the conversation are in the address (`?item=…&c=…`, `src/lib/params.ts`); each runs on its
  own. The browser reads rows through `src/lib/db.ts` (`useRows`), refreshed after every tool step (`dbChanged()`).
- Settings: the .env file gives the defaults (`.env.example`), changes in Settings are saved over them, "Reset to .env"
  forgets them. Settings › AI and Power BI have "Test the connection".
- UI: shadcn components (`src/components/ui`), tokens in `src/styles.css` (light / dark, primary color from Settings),
  `Workspace`, `Pills`, `Empty`, `Section`, `DataGrid`. English UI named "Assistant"; the AI answers in the user's language.
- Every text sent to the model lives in `src/prompts/` or in a tool's description.
- **Commits**: Sami is the only author. No `Co-Authored-By` line (nor any other mention of Claude) in
  commit messages or pull requests, whatever the default attribution says.
- Write code like the surrounding code: short doc comments saying why, same naming and idioms.
- Verify changes before saying they work: `scripts/checks/agent.ts <screen> '<scope>' '<message>' ['<answer>'…]` runs
  agent turns from the command line (`HUB_PROVIDER` / `HUB_MODEL` to try another provider; `HUB_DB` for a throwaway
  database), `maia-mock.ts` checks the TrustLayer format, `flow-v3.ts` drives the UI in a headless browser against
  `bun dev` (screenshots in `.local/`), `rows.ts` / `slides.ts` / `teams-mock.ts` check the engines,
  `bun run test` runs the unit tests (each file in its own process). `bun --watch` restarts the server when a server
  file changes: do not edit server files while a check runs.
