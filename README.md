# Assistant

Power BI reports, analyses and PowerPoint decks, with AI assistants that explore, ask, then act. Everything is
rows of one SQLite database: the assistants read and change them with SQL, and the real files (.pbix, .pptx,
.xlsx, .pdf) are made from them.

- **Trainer**: ask about a report; the assistant reads it, sets the right slicers and filters, explains.
- **Builder**: drop a .pbix and change it from a sentence, a screenshot or reference reports; edit it in Power BI too.
- **Data Scientist**: tables on semantic models and uploaded files, shown like Power BI's; downloaded as an Excel
  workbook whose CUBE formulas stay connected to Power BI.
- **Presenter**: decks written in markdown with reusable layouts, several live Power BI views per slide (each with
  its page and filters), editable PowerPoint and PDF exports.
- **Messager**: Teams assistants, each with its chat, trigger, documents, models, capabilities and hourly limit.
- **Library**: every table in a grid (models, reports, SharePoint documents, presentations, analyses, layouts,
  messengers, conversations), with add by link, one-click refresh and a JSON export.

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

Everything is in `.local` (or `HUB_DATA_DIR`): the database `assistant.db` (or `HUB_DB`), settings, uploaded files.
Back it up: it is not tracked by Git. Several people can use one server: each signs in to Microsoft, sees their own
work and the public models, reports and layouts.

The schema is `server/db/schema.ts`; after changing it, `bun run db:generate` writes the migration (run at start).

Each messenger watches one Teams chat while the server is running and sends messages as its owner, with its name as
a signature. To attach a file, it uploads a copy to `Assistant attachments` in OneDrive and shares it with the
chat's members; if that cannot be verified, it does not send the file.
