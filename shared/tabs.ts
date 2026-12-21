/**
 * The general chat's viewer: tabs next to the conversation, opened and closed by the user or the assistant, each
 * showing one thing — a library report (live Power BI), a pivot of a semantic model (a DAX query), a document, a
 * workbook, a presentation, an analysis, a file (attached or made), a folder of the user's computer or one of its
 * files, or a note written by the assistant. Kept with the conversation (conversation.tabs).
 */
import type { FileRef } from "./types";

export const TAB_KINDS = ["report", "table", "document", "workbook", "presentation", "analysis", "file", "folder", "folder_file", "markdown"] as const;
export type TabKind = (typeof TAB_KINDS)[number];

/** A pivot of a query's result: its rows, one column whose values become the headers, the values summed. */
export type Pivot = { rows: string[]; columns?: string; values: string[] };

export type ViewTab = {
  id: string;
  kind: TabKind;
  title: string;
  /** The row shown: report, resource, workbook, presentation, analysis id; the semantic model of a table. */
  ref?: number;
  /** A report's page (name or display name); a workbook's sheet. */
  page?: string;
  sheet?: string;
  /** A table: its DAX query (on the model `ref`) and how it is pivoted. */
  dax?: string;
  pivot?: Pivot;
  /** A file of the app (attached in the chat, or made by the assistant). */
  file?: FileRef;
  /** A folder of the user's computer (its name in the chat) and a path inside it. */
  folder?: string;
  path?: string;
  /** A note written by the assistant. */
  markdown?: string;
};

/** The viewer as the browser has it when a message is sent: its tabs and the one shown. */
export type Viewer = { tabs: ViewTab[]; active?: string };

/** A computer folder chosen in the general chat, and whether the browser may still read and write it. */
export type ComputerFolder = { name: string; access: "granted" | "prompt" | "denied" | "none" };

/** Files read as text in a computer folder (the others: converted to markdown, or pictures). */
export const TEXT_FILE = /\.(md|markdown|txt|json|jsonc|csv|tsv|xml|html?|css|js|jsx|ts|tsx|py|sql|dax|tmdl|pbir|pbip|pbism|yaml|yml|ini|cfg|toml|log|r|m|ps1|sh|bat|env\.example)$/i;
export const IMAGE_FILE = /\.(png|jpe?g|gif|webp|bmp|svg)$/i;

/** One line per tab for the assistant: what the user has open next to the chat. */
export function tabLine(t: ViewTab, active: boolean) {
  const what =
    t.kind === "report" ? `report ${t.ref}${t.page ? ` page "${t.page}"` : ""}` :
    t.kind === "table" ? `table on dataset ${t.ref}${t.pivot ? " (pivot)" : ""}` :
    t.kind === "file" ? `file ${t.file?.id} "${t.file?.name}"` :
    t.kind === "folder" ? `folder "${t.folder}"${t.path ? `/${t.path}` : ""}` :
    t.kind === "folder_file" ? `file "${t.folder}/${t.path}"` :
    t.kind === "markdown" ? "a note" :
    `${t.kind} ${t.ref}${t.sheet ? ` sheet "${t.sheet}"` : ""}`;
  return `- [${t.id}] "${t.title}": ${what}${active ? " — shown now" : ""}`;
}
