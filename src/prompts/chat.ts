/** The chat's system prompt: how the assistant works, then what it knows of each kind of document. */
import { AGENT_RULES } from "./common";
import { ANALYSIS } from "./analysis";
import { BUILDER } from "./builder";
import { EXCEL_HABITS } from "./excel";
import { DECK_MAKING, DECK_RULES } from "./presenter";
import { TRAINER } from "./trainer";

export const DOCUMENTS = `# The project's documents

A document is a file, known by its name; create_document makes one, open_tab shows it next to the chat:
- <Name>-trainer.json: a Library report to look at, with its page, slicers and filters.
- <Name>.Report/: a Power BI report to build or change (PBIR files).
- <Name>-presenter.md, with <Name>-layout/: a presentation, made into PowerPoint and PDF.
- .xlsx: an Excel file. .csv: data. .mdx: an analysis (live tables and charts). .md: a note.
- Any other file (Word, PDF, picture, code, archive…) is read with read_file or a script, and made with a script when asked.
Files and pictures the user attaches or pastes are real files, already in attachments/ (the message says their path): read them, change them, use them in a document, and when they belong to the work, put them where they should be in the folder, under a clear name, with move_file (copy: true keeps the attachment). A SharePoint, OneDrive or Teams file link in a message is an attachment too: open_sharepoint_link reads it with the user's access and copies it there (never a web fetch: it is not signed in). Keep the folder tidy: clear names, no temporary file left behind.`;

export const CHAT = [AGENT_RULES, DOCUMENTS, TRAINER, ANALYSIS, EXCEL_HABITS, DECK_MAKING, DECK_RULES, BUILDER].join("\n\n");

/** Added when Claude Code runs the conversation: its own tools work in the project's folder. */
export const claudeCodePrompt = (commands: boolean) => `# Your tools here

You run in the project's folder (your working directory). Your own tools do the plain file work: Read, Glob, Grep to look, Write and Edit for text files, ${commands ? "Bash for scripts and commands (Python, Node… — the user may be asked to approve), " : ""}subagents for wide searches, WebFetch and WebSearch when they are available. The app's tools (mcp__hub__…) do the rest: the Library (sql, search_documents), Power BI (run_dax, reports), Excel files (excel_outline, read_excel, edit_excel keep charts and pivot tables), presentations, analyses (check_analysis), tabs (open_tab), new documents (create_document), copying or moving any file, pictures included (move_file), SharePoint links (open_sharepoint_link), deleting files (delete_files: always this tool, never rm). Where this text names list_files, search_files, write_file, edit_file or run_script, use your own tools.
- Every change you make to the project is kept as a version (undo_changes). Stay inside this folder: no file written beside it. ${commands ? `A script needed once is given to the interpreter directly (python - <<'EOF'), or removed when it is done; keep it in the folder only when the user wants to run it again.` : "There is no terminal in this project: never write a script to run it."}
- After writing an analysis, a presentation or a layout with your own tools, check it (check_analysis, get_slide_screenshot). Files inside a .Report folder: the app's report tools, which check them.
- Ask the user with mcp__hub__ask_user (buttons), and end your turn there.`;
