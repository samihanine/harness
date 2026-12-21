# Code structure

```
server/                 the Bun server (API, AI, Microsoft, SharePoint)
  main.ts               routes (/api/…), static app in production, same-origin check
  session.ts            the session cookie, bound to a user once they sign in to Microsoft
  settings.ts           settings in .local/settings.json (secrets never sent to the browser)
  files.ts              files in .local/files (uploads, captures, PowerPoint versions)
  db/                   SQLite + drizzle: schema.ts, migrations/ (drizzle-kit), index.ts (open, users, asUser),
                        sql.ts (the assistant's SQL: per-user views, writable scope, change log, checks, undo),
                        layouts.ts (the built-in slide layouts as rows)
  routes/db.ts          the Library's grids: read and change any table as the user, through sql.ts
  elements/             each kind of row's hooks on change: report (read only rows), presentation, analysis, library
  folders/              Builder reports as folders of PBIR files: store.ts (the user's folder through the screen, or
                        the server's; snapshots), outline.ts (outline, patches, checks), report.ts (preview, .pbix, pull)
  library/              add and refresh by link: datasets (model as rows), reports (PBIR as rows), resources
                        (SharePoint documents as markdown: markdown.ts; Confluence pages: confluence.ts)
  ms/                   device-code sign-in (auth.ts, tokens per user), Power BI / Fabric / Graph REST (api.ts)
  pbi/                  DAX with limits, model reading, definitions (TMDL, PBIR, PBIR-Legacy as PBIR: legacy.ts),
                        PBIR ⇄ rows (rows.ts), .pbix (pbix.ts), visual specs, layout, catalog, resolve
  llm/                  provider-neutral messages; Anthropic, Maia (TrustLayer), Claude Code
  agent/                the agent loop (run.ts), each screen's prompt, tables and tools (screens.ts)
  trainer/view.ts       the Trainer's view (report_state rows) kept in step with the embedded report
  analysis/             the Data Scientist: sources (models, files as raw_<id> tables), compute.ts (DAX / SQL),
                        xlsx.ts (the workbook with CUBE formulas connected to Power BI)
  presenter/deck.ts     a presentation's rows as markdown and templates
  workbook/engine.ts    the Excel screen: an uploaded workbook read and changed with ExcelJS (operations, versions)
  capture/browser.ts    headless browser: report pictures, embedded structures, PDF pages
  slides/render.ts      presentations: pictures, PDF and native PowerPoint of templates × markdown
  pptx/                 reading an attached .pptx (ooxml.ts) and its pictures through OneDrive (render.ts)
  teams/                the Teams assistant: Graph chat calls (api.ts), the watching loop (bot.ts), the files people
                        send (attachments.ts), live labels (progress.ts)
shared/                 types and formats used by both sides (chat events, slides and templates, links, viewer tabs)
src/
  routes/               one file per screen (library.tsx: the tables in grids; chat.tsx: the general assistant)
  components/           Workspace, ChatPanel (resources menu), DataGrid, pickers, screen icons, shadcn ui/
  features/             screen parts: powerbi (embed), folder (the user's report folders, Files tab; computer.ts: the
                        general chat's folders), chat (the viewer's tabs), workbook (a sheet), analysis (a table),
                        views (model, report structure, DAX), presenter, mascot
  tools/                every tool of the AI, one file per tool (run on the server): db/ (sql, describe_tables,
                        undo, create_report), folder/ (the Builder's report files), browser/ (actions on the embedded
                        report), powerbi, presenter,
                        analysis, excel (the Excel screen's workbook), chat (the viewer's tabs, files and computer
                        folders), teams
  prompts/              every prompt
  skills/               the assistant's use cases (one markdown file each), put in the Teams system prompt
  lib/                  api, db (rows from the server, refreshed after each change), chat (SSE, runs per
                        conversation), params (item and conversation in the address), store (files, local choices),
                        settings, theme
assets/template/        the deck template's pictures
assets/theme/           the Power BI theme put on every .pbix the app imports, makes or sends
scripts/                dev.ts (bun dev), checks/ (headless checks, *.test.ts), security/ (audit), make-template-assets.ts
```
