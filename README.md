# Assistant

One chat, in projects, with an assistant that works on the files of a folder of your computer: Power BI reports,
analyses, presentations, Excel, and any other file. It reads, writes, runs scripts when you agree, and keeps every
version.

- **Report view** (`Sales-trainer.json`): a Power BI report with its page, slicers and filters.
- **Report to build** (`Sales.Report/`): a Power BI project's report, changed from a sentence, a screenshot or references.
- **Presentation** (`Review-presenter.md`, layouts in `Review-layout/`): editable PowerPoint and PDF exports, Power BI views kept live in PowerPoint (Power BI's add-in) or as pictures.
- **Excel and CSV** (`Budget.xlsx`, `data.csv`): changed with charts and pivot tables kept.
- **Analysis** (`Revenue.mdx`): key figures, tables, pivots and charts computed again at each opening; exported to an
  Excel workbook connected to Power BI.
- **Library**: models, reports, SharePoint and Confluence documents, layouts, for every project.
- **Project settings**: general instructions, terminal commands (off by default), what of the Library it may use, and the
  Teams chats linked to it: shown in the project, read only, answered by the assistant where answers are on.

## Run

```bash
bun install
bun dev            # app http://localhost:3300, API :3301
```

Sign in to Microsoft in Settings › Power BI, choose the AI in Settings › AI (Maia, Claude Code or an Anthropic key;
`ANTHROPIC_API_KEY`, `MAIA_CLIENT_ID` / `MAIA_CLIENT_SECRET` are read from `.env`). Add models, reports and
SharePoint documents in the Library by their links.

Production: `bun run build && bun run start` (one port, 3300), or `bun run export:server` (one executable;
`HOST` and `HUB_ALLOWED_HOSTS` to serve a network). Pictures of reports need Edge or Chrome on the machine.

## Data

Everything is in `.local` (or `HUB_DATA_DIR`): the database `assistant-v4.db` (or `HUB_DB`), settings, the projects made by the app,
the versions of changed files.
Back it up: it is not tracked by Git. Several people can use one server: each signs in to Microsoft, sees their own
work and the public models, reports and layouts.

The schema is `server/db/schema.ts`; after changing it, `bun run db:generate` writes the migration (run at start).

A project's Teams assistant watches the linked chats whose answers are on, while the server is running, and sends messages
as its owner, with its name as a signature. To attach a file, it uploads a copy to `Assistant attachments` in OneDrive and shares it with the
chat's members; if that cannot be verified, it does not send the file.
