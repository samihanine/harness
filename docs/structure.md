# Code structure

```
server/                 the Bun server (API, AI, Microsoft, SharePoint)
  main.ts               routes (/api/…), static app in production, same-origin check
  session.ts            the session cookie, bound to a user once they sign in to Microsoft
  settings.ts           settings in .local/settings.json (secrets never sent to the browser)
  files.ts              files in .local/files (uploads, captures)
  projects/             the projects' folders: index.ts (create, paths kept inside), system.ts (the computer's folder
                        dialog, opening a file, scripts), versions.ts (history, undo), documents.ts (new documents,
                        checks, exports)
  db/                   SQLite + drizzle: schema.ts, migrations/ (drizzle-kit), index.ts (open, users, asUser),
                        sql.ts (the assistant's SQL: per-user views, change log, checks, undo),
                        layouts.ts (the built-in slide layouts as rows)
  routes/               db.ts (the Library's grids, through sql.ts), projects.ts (projects, folders, files, reports)
  elements/             each kind of row's hooks on change: report, layout, library
  folders/              report folders of PBIR files: store.ts (files, snapshots), outline.ts (outline, patches, checks),
                        report.ts (preview, .pbix, pull)
  library/              add and refresh by link: datasets (model as rows), reports (PBIR as rows), resources
                        (SharePoint documents as markdown: markdown.ts; Confluence pages: confluence.ts), access.ts (what a
                        project may use of it)
  ms/                   device-code sign-in (auth.ts, tokens per user), Power BI / Fabric / Graph REST (api.ts)
  pbi/                  DAX with limits, DAX Studio's command line (dscmd.ts), usage metrics (audience.ts), model reading, definitions (TMDL, PBIR, PBIR-Legacy as PBIR: legacy.ts),
                        PBIR ⇄ rows (rows.ts), .pbix (pbix.ts), visual specs, layout, catalog, resolve
  llm/                  provider-neutral messages; Anthropic, Maia (TrustLayer), Claude Code
  agent/                the agent loop (run.ts), one tool call (call.ts, shared with the sandboxes), the two assistants' prompts and tools (screens.ts)
  trainer/view.ts       a -trainer.json file and the embedded report's view
  analysis/             .mdx analyses: files.ts (csv / xlsx as SQL tables), compute.ts (each query, DAX or SQL),
                        xlsx.ts (the workbook with CUBE formulas connected to Power BI)
  presenter/deck.ts     a -presenter.md and its layouts as a deck
  workbook/             engine.ts (a workbook read and changed with ExcelJS), keep.ts and refs.ts (its charts and pivot
                        tables put back)
  sandbox/              the folders opened in VS Code: create.ts (their files), documentation.ts (the Library as files),
                        call.ts (the command line's calls, logs), memory.ts (what the app's assistant is told of one)
  capture/              browser.ts (headless browser: report pictures, embedded structures, PDF pages), performance.ts (a
                        page's times, by visual)
  slides/render.ts      presentations: pictures, PDF and native PowerPoint of templates × markdown;
                        live.ts (Power BI's add-in in the PowerPoint), live-test.ts (the PowerPoint that tests it),
                        places.ts (where a page's visuals are really drawn, groups included)
  pptx/                 reading an attached .pptx (ooxml.ts) and its pictures through OneDrive (render.ts)
  teams/                the Teams assistant: Graph chat calls (api.ts), the watching loop and the linked chats (bot.ts), the files people
                        send (attachments.ts), live labels (progress.ts)
shared/                 types and formats used by both sides: files.ts (document types by name), tabs.ts, trainer.ts, mdx.ts
                        (the analysis components), slides, links, chat events
src/
  routes/               index.tsx (the chat), library.tsx, settings.tsx, iframe.powerbi.tsx
  components/           Page, DataGrid, pickers, markdown, shadcn ui/
  features/             chat (messages, composer, conversation), projects (sidebar, dialogs), files (the tabs' viewers,
                        the tree, the new-tab dialog), analysis (an .mdx drawn, its charts), presenter, workbook (a
                        sheet), views (model, report structure), powerbi (embed), teams (a linked chat, a
                        project's Teams settings), mascot
  tools/                every tool of the AI, run on the server: files (list, read, write, search, delete, scripts, undo,
                        documents, tabs), analysis, excel, folder (report files), presenter, powerbi, browser (actions on
                        the embedded report), library (add and refresh, sandboxes only), db (sql), documents (the Library's), common (ask_user), teams
  prompts/              every prompt
  skills/               the assistant's use cases (one markdown file each), put in the Teams system prompt
  lib/                  api, projects (a folder followed), db (rows), teams (the linked chats), chat (SSE, runs per conversation), address, store,
                        settings, theme
assets/template/        the deck template's pictures
assets/theme/           the Power BI theme put on every .pbix the app imports, makes or sends
scripts/                dev.ts (bun dev), sandbox.ts (bun run sandbox), hub.ts and hub-local.ts (a sandbox's command line), checks/ (headless checks, *.test.ts), security/ (audit), make-template-assets.ts
```
