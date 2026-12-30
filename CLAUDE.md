# Instructions for Claude

Assistant v4: a Bun server (`server/`) and a React app (`src/`, TanStack Router + Vite) on the user's own computer: one
chat, in projects, with an assistant that works on the files of a folder — Power BI reports, analyses linked to Power BI,
PowerPoint decks, Excel, anything else. The work is files (the user's own); SQLite holds the projects, the conversations,
the Library, the Teams assistants. The screen (`src/routes/index.tsx`, `src/features/chat/conversation.tsx`): on the left
new chat, search, projects, history, Library and Settings; the chat; on the right the open files as tabs and the folder's
tree (all foldable). Code layout: `docs/structure.md`.
Run with `bun dev` (app on :3300, API on :3301), check with `bun run typecheck` and `bun run test`;
`bun run build && bun run start` serves the built app and the API on one port; `bun run export:server` makes one
executable (the app, the headless browser's scripts and the template's pictures embedded).

## Architecture

- **The server holds the secrets and calls the services**: Microsoft (Power BI, Fabric, Graph — SharePoint and
  OneDrive included — one device-code sign-in per user with the Microsoft Office public client, no app registration),
  the AI, and Confluence when set up (Settings › Confluence or `CONFLUENCE_*` in .env; a Confluence link fails without). The browser only gets a Power BI token for its embeds. Two external dependencies: Microsoft and the AI
  provider. The server listens on 127.0.0.1 and refuses other origins.
- **Projects** (`server/projects/`): a project is a folder: one of the user's computer, or one made in
  `.local/projects`. The server reads and writes it by path (never outside: `resolvePath`, links followed); a folder that is itself a report (`definition.pbir` in it) shows its report
  as `<Name>.Report/…` (`rootReport`). A conversation
  without a project gets a folder of its own at its first file and can be moved into a project. A project has its
  settings (`src/features/projects/dialogs.tsx`): instructions, favorite Library items (given to the AI in each of its
  conversations), `excluded` items (`server/library/access.ts`: `withAccess` around every tool call; new readings of the
  Library for the AI use `allowedSql` / `isAllowed`), `commands` (terminal, off by default), its Teams chats. A path given
  by the AI goes through `inProject` (Claude Code gives absolute ones). Every change (the AI's, a
  script's, the user's) is a version (`versions.ts`; `undo_changes`, the tree's History). Only deletions are confirmed.
- **Document types by name** (`shared/files.ts`): `X-trainer.json` (a report's link, page, slicers, filters),
  `X.Report/` (PBIR), `X-presenter.md` + `X-layout/` (one JSON per layout), `X.mdx` (an analysis), `.xlsx`, `.csv`; every
  other file is read as well as it can be (pictures, PDF, Office, text).
- **Database** (`server/db/`): bun:sqlite + drizzle (`schema.ts`; `bun run db:generate` writes the migration, embedded
  and run at start). Several users: a session cookie is bound to a user when they sign in to Microsoft (their refresh
  token in `ms_token`); every request runs `asUser`, `currentUserId()` anywhere. Models, reports and layouts can be
  public (reusable by everyone); the rest is the owner's. Started from zero: no migration of earlier versions' data.
- **SQL for the AI** (`server/db/sql.ts`): the `sql` tool reads the Library's per-user views and changes what the user
  may; typed columns and each kind's checks (`server/elements/*`) refuse a wrong change, which is undone whole.
- **LLM layer** (`server/llm/`): one message format (`types.ts`) for three providers, chosen in Settings › AI:
  `maia.ts` (the group's TrustLayer v2), `anthropic.ts` (API key, streaming, adaptive thinking, prompt caching, refusal
  fallback), `claude-code.ts` (Claude Code through the Agent SDK, working in the project's folder with all its own tools —
  files, commands, Python, subagents, web — and the app's as an in-process MCP server; its commands go through the same
  agreements, its changes become versions through hooks, its session is resumed at the next message),
  `maia-web.ts` (MAIA's web chat with tool calls emulated as JSON; the tools and instructions given again at each user
  message and every few steps, a MAIA conversation too long started again in short; MAIA's own file generation refused).
- **Agent** (`server/agent/run.ts`): append-only conversations kept in the database (`conversation`, `message`); native
  tool calls, pictures in and out. Two assistants (`server/agent/screens.ts`): `chat` and `teams`; prompts in
  `src/prompts/`. Each message carries the open tabs (`scope.viewer`, `shared/tabs.ts`, kept in `conversation.tabs`).
- **Agreements**: `run_script` (Python, JavaScript, a command, in the project's folder) exists only where the project
  allows commands (so do Claude Code's shell tools); it asks the user each time unless
  Settings › AI › Scripts allows them; deleting is always asked. A refusal is final. Never in Teams.
- **Tools**: one file per tool in `src/tools/<area>/` (zod args, description, `run` on the server). Tools that act on the
  embedded report call a browser action (`ctx.browser`, `src/tools/browser/`).
- **Performance and audience** (`src/tools/powerbi/performance.ts`, `audience.ts`; the chat and the sandboxes, never Teams):
  `dax_performance` and `dax_studio` run DAX Studio's `dscmd.exe` (`server/pbi/dscmd.ts`, `HUB_DSCMD`; XMLA of a Fabric /
  Premium workspace, or a file open in Power BI Desktop) with the app's Power BI token in its environment, never in its arguments;
  without it, whole times through the API (`timeDax`), said as such. `visual_performance` opens the page in a fresh
  browser context (`server/capture/performance.ts`). `report_audience` reads the workspace's "Usage Metrics Report" model,
  whose tables are discovered, never assumed (`server/pbi/audience.ts`), by the API then XMLA. Check: `performance.test.ts`.
- **Sandboxes** (`server/sandbox/`, `bun run sandbox [folder]`): a folder outside this repository (else its agent would read
  this file), also a project of the app, for Copilot or Claude Code in VS Code / a terminal. No MCP: `scripts/hub.ts` calls the
  chat's tools through the running app (`/api/sandbox/run`, 127.0.0.1 only) or `scripts/hub-local.ts`, so a new tool of the chat
  is there at once. The database is the reference: `documentation/` (the Library as markdown / CSV) is written from it
  (every 20 s while the app runs, and after each call). Its AGENTS.md and skills come from `src/prompts/sandbox.ts` and the chat's
  prompts; `bun run sandbox` again brings them up to date, a file the user changed is kept. What `ctx.approve` asks needs
  `--yes`. Check: `sandbox.test.ts`.
- **Seeing what the user sees**: a headless browser on the server (`server/capture/browser.ts`, Playwright with the
  installed Edge / Chrome) embeds the report with the user's view state and takes a picture.
- **Power BI Pro by default**: no Premium-only API. Model refreshes are never started by the AI. Every DAX query goes
  through `dax()` (`server/pbi/dax.ts`: row limit, timeout, queue, cache) with the limits of Settings › Power BI.

## Conventions

- Deterministic code over free generation: the AI writes short sources and code makes the result (visuals from a spec:
  `server/pbi/visual-spec.ts`; slides `server/slides/render.ts`; workbook `server/analysis/xlsx.ts`).
- Library (`src/routes/library.tsx`, `server/library/`): models and reports are added by their Power BI link and read
  into rows (a model's tables, columns, measures, relationships; a report's pages, visuals, fields, properties,
  filters, bookmarks); "Refresh" reads them again. Removing a report, a model or a slide removes everything under it (pages, visuals, slides' views…); only a model a report uses cannot be removed. Embed-only reports (`kind: library`, `detail: embed` when the definition cannot be read: pages, visuals, fields, filters and slicer selections from the embed) are distinguished from the projects'
  report folders (`kind: pbix`). Resources are SharePoint / OneDrive documents or Confluence pages
  (`server/library/confluence.ts`: `/wiki/x/<code>` short links, `/pages/<id>`, `viewpage.action?pageId=`, `/display/…`;
  the page title as name) by link, converted to markdown (`server/library/markdown.ts`), one document = one row; a
  folder's link adds its direct children (no .aspx pages); several links at once, separated by commas (a progress bar); descriptions are written by people. The AI reads documents a bounded piece at a
  time (`server/library/passages.ts`): `search_documents` (keywords → best passages, 8 000 characters at most) and
  `read_document` (parts of ~6 000 characters, outline first), never their markdown through SQL; every chat reaches every
  document (a messenger's chosen ones are announced with their sections); the Library downloads a document's markdown
  (`/api/library/resources/<id>/markdown`). A SharePoint link in a chat message is
  an attachment: `open_sharepoint_link` (`src/tools/files/sharepoint.ts`) copies the file in `attachments/` and reads it
  (never in Teams: others would use the owner's access). A tool result is cut at 30 000 characters. JSON
  export: `/api/library/export`, each table alone as JSON or CSV: `/api/db/<table>/export.json|csv`.
- Report folders (`server/folders/`, `src/tools/folder/`): `X.Report/` in the project. The AI works with
  `report_outline` → `read_report_files` (paths, folders or patterns such as `definition/pages/*/visuals/*/visual.json`)
  → `write_report_files` (whole JSON or JSON patches, checked first: JSON, fields against the model, names, pageOrder,
  layout) or `add_report_visuals` (visual.json from a short spec), then `preview_report`. The preview is a copy in My
  workspace imported from the files when their hash changed (the headless browser's embed is loaded again at once in its open page:
  `reloadReport`); Edit mode's save is written back into the folder; the .pbix
  is made from the files. Old formats (report.json, .pbix) are converted to PBIR on request. Checks: `folders.test.ts`,
  `rows.ts`, `legacy.ts`, `pbix.ts`.
- Trainer files (`shared/trainer.ts`, `server/trainer/view.ts`): the embedded report follows the file and the user's
  filters are saved in it; a hierarchy slicer takes a tree; `get_visual_data` falls back to DAX when Power BI refuses the
  export. Figures are checked with DAX.
- Analyses (`shared/mdx.ts`, `server/analysis/`, `src/features/analysis/`): `.mdx` with fixed components only (Query, KPI,
  Table, Pivot, Chart, PowerBI, Row, Tabs, Callout), never free React. A `<Query>` is DAX on a model of the Library or SQL
  on a file of the project; it is computed again at each opening. `check_analysis` gives its errors and figures.
  "Excel" writes a workbook whose CUBE formulas stay connected to the models.
- Excel (`server/workbook/engine.ts`, `src/tools/excel/`): `excel_outline` → `read_excel` → `edit_excel` (a list of
  operations, all or none). ExcelJS loses charts and pivot tables: `keep.ts` puts the file's original parts back, with
  their references following the rows and columns moved (`refs.ts`). Read-only in the app ("Open in Excel"). Check:
  `workbook.test.ts`.
- Presentations (`server/presenter/deck.ts`): the look apart from the content (`shared/slides.ts`). Content is one
  markdown, slides separated by `---` (`template:`, `# Title`, body, `![](…)`, `**value** label` items, Power BI views);
  layouts are the Library's or the `-layout` folder's. The same HTML draws the app, the AI's pictures and the PDF; the
  PowerPoint is native and editable (pptxgenjs), its Power BI views live by default (`server/slides/live.ts`: Power BI's
  add-in, a page or one visual each; `views=pictures` otherwise). A part of a page is the whole page live, first on the slide,
  enlarged so that the part falls on its box, the rest under masks (`render.ts` `addZone`; Settings › Power BI › Live views:
  "visuals" gives one add-in per visual). `live-test.ts` (`/api/slides/live-test`) makes the PowerPoint that tells how the
  add-in shows on a computer (`CHROME`: the room its Filters pane and bar take).
  Explaining a report: a layout with a `view` (built-in `explain`), the page's link once, items with `@visual` (or `@zone` in
  page pixels), `crop:` for a wider part. `viewProblems` (`shared/slides.ts`) refuses a part drawn under 60 % of its size,
  unknown visuals, views or frames placed by hand: said by `get_slide_screenshot`, blocking for `export_document`. Never split
  automatically. The add-in needs the `config` of the report's embed address (`live.ts`), without it a view stays
  a picture. Numbered marks are native shapes drawn by the engine (items' `@visual`, `@zone`, `@box`), never an overlay
  picture; texts fit their box and lists of any length fit theirs (`items` "stack": `grow`, `spread`, `stretch`).
  Check: `scripts/checks/slides.ts`, `slides-fit.test.ts`, `pptx-export.test.ts`.
- Framed Power BI (`src/routes/iframe.powerbi.tsx`): `/iframe/powerbi?report=…&page=…[&x&y&w&h]` shows one page of a
  library report (row id or Power BI id; page name or display name) with nothing around it; x, y, w, h (page pixels)
  cut a rectangle scaled to the frame, else the whole page; not found: a grey 400×200 box.
- Teams assistants (`server/teams/`, a project's settings › Teams): one per project (`messenger`, `messenger_chat`), with
  the project's instructions and Library items. A linked chat is shown in the project (violet, first, `?t=<row>`, read
  only: `src/features/teams/`), answered only when `enabled` (off when linked), within the hourly limit. Its files are
  made in the project's `Teams/<chat>` folder; the project's own files are read with `project_files` only when allowed
  (`can_files`); files reach the chat only through `attach_document`. No script there. Who the user is
  comes from their token (never `/me`, which Graph throttles); a chat's messages are read once for the loop and the screen.
  Check: `scripts/checks/teams-mock.ts`, `teams-reading.test.ts`.
- The address holds the conversation or the project (`?c=…`, `?p=…`, a Teams chat `?t=…`, `src/lib/address.ts`). The browser follows a
  project's folder (`src/lib/projects.ts`: another program's changes are shown within seconds; a text being edited is
  never overwritten: a conflict is said).
- Settings: the .env file gives the defaults (`.env.example`), changes in Settings are saved over them, "Reset to .env"
  forgets them. Settings › AI and Power BI have "Test the connection".
- UI: shadcn components (`src/components/ui`), tokens in `src/styles.css` (light / dark, primary color from Settings),
  `Page` (Library, Settings), `Pills`, `Empty`, `Section`, `DataGrid`; charts use the `--series-*` colors. English UI named "Assistant"; the AI answers in the user's language.
- Every text sent to the model lives in `src/prompts/` or in a tool's description.
- **Commits**: Sami is the only author. No `Co-Authored-By` line (nor any other mention of Claude) in
  commit messages or pull requests, whatever the default attribution says.
- Write code like the surrounding code: short doc comments saying why, same naming and idioms.
- Verify changes before saying they work: `scripts/checks/agent.ts <folder> '<message>' ['<answer>'…]` runs agent turns
  from the command line (`HUB_PROVIDER` / `HUB_MODEL` to try another provider, `HUB_ALLOW=1` to agree to scripts, `HUB_DB`
  and `HUB_DATA_DIR` for throwaway data), `maia-mock.ts` checks the TrustLayer format, `flow-v4.ts` drives the UI in a
  headless browser with that mock (its header gives the `bun dev` to run; screenshots in `.local/`), `rows.ts` /
  `slides.ts` / `teams-mock.ts` check the engines, `bun run test` runs the unit tests (each file in its own process).
  `bun --watch` restarts the server when a server file changes: do not edit server files while a check runs.
