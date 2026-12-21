/**
 * Each screen's agent: its system prompt, its tools (src/tools), what it may change (its element: the report, the
 * presentation, the analysis on screen, or what it creates when none is chosen yet) and the reminder put at the top of
 * every message (the element, what is read only, the tools, the tables).
 */
import type { ChatScope, ItemRef, ScreenId } from "@shared/types";
import type { MessengerCapabilities } from "@shared/messenger";
import type { Writable } from "../db/sql";
import type { Tool } from "@/tools/tool";
import { describeTables, sql, undo } from "@/tools/db/sql";
import { createReport } from "@/tools/db/create-report";
import { readDocument, searchDocuments } from "@/tools/documents/documents";
import { runDax } from "@/tools/powerbi/run-dax";
import { getPageScreenshot } from "@/tools/powerbi/screenshot";
import { getVisualData } from "@/tools/powerbi/visual-data";
import { getSlideScreenshot, readPowerPoint } from "@/tools/presenter/presenter";
import { getTableData, importFile } from "@/tools/analysis/analysis";
import { TEAMS_TOOLS, sendGif, sendReportPicture } from "@/tools/teams/teams";
import { attachDocument, importMessageFile } from "@/tools/teams/documents";
import { FOLDER_TOOLS } from "@/tools/folder/report-files";
import { EXCEL_TOOLS, createWorkbookTool } from "@/tools/excel/excel";
import { EXCEL } from "@/prompts/excel";
import { CHAT } from "@/prompts/chat";
import { VIEWER_TOOLS } from "@/tools/chat/viewer";
import { FILE_TOOLS } from "@/tools/chat/files";
import { TRAINER } from "@/prompts/trainer";
import { BUILDER } from "@/prompts/builder";
import { SCIENTIST } from "@/prompts/scientist";
import { PRESENTER } from "@/prompts/presenter";
import { MESSENGER_SETUP, teamsPrompt } from "@/prompts/teams";
import { row } from "../db";

/** What a turn knows to choose its tools and scope. */
export type TurnInfo = { conversationId: string; userId: number; scope: ChatScope; item?: ItemRef; capabilities?: MessengerCapabilities; created: ItemRef[] };

/** `chatMember`: no clarification question first (an assistant in a chat answers at once, or not at all). */
export type ScreenAgent = {
  system: (t: TurnInfo) => string;
  tools: (t: TurnInfo) => Tool[];
  writable: (t: TurnInfo) => Writable[];
  /** The tables this screen works with (their columns are given in the system prompt). */
  tables: string[];
  chatMember?: boolean;
  /** Answers the first message at once (asks only when needed): the general chat. */
  answersFirst?: boolean;
};

const MODEL_TABLES = ["dataset", "model_table", "model_column", "measure", "relationship", "hierarchy"];
const REPORT_TABLES = ["report", "page", "visual", "visual_field", "visual_property", "page_property", "filter", "bookmark", "report_measure"];
const SLIDE_TABLES = ["presentation", "slide", "slide_visual", "slide_visual_filter", "layout", "layout_element"];
const ANALYSIS_TABLES = ["analysis", "source", "analysis_table", "analysis_column", "analysis_filter", "analysis_format"];
const conversation = (t: TurnInfo): Writable => ({ kind: "conversation", id: t.conversationId });
const own = (t: TurnInfo, kind: ItemRef["kind"]) => (t.item?.kind === kind ? [{ kind, id: t.item.id } as Writable] : [{ created: true, kinds: [kind] } as Writable]);
const read = [sql, describeTables, runDax, searchDocuments, readDocument];

const AGENTS: Record<ScreenId, ScreenAgent> = {
  chat: {
    // Every screen's abilities, on several documents at once (those it makes are the conversation's), with the files
    // attached, the user's computer folders and the viewer's tabs.
    answersFirst: true,
    system: () => CHAT,
    tables: [...MODEL_TABLES, ...REPORT_TABLES, ...ANALYSIS_TABLES, ...SLIDE_TABLES, "workbook", "resource"],
    tools: () => [
      ...read, undo, ...VIEWER_TOOLS, ...FILE_TOOLS, getPageScreenshot, getVisualData, getTableData, importFile,
      getSlideScreenshot, readPowerPoint, ...EXCEL_TOOLS, createWorkbookTool, createReport, ...FOLDER_TOOLS,
    ],
    writable: (t) => [
      { created: true, kinds: ["analysis", "presentation"] },
      { owned: true, kinds: ["layout"] },
      ...t.created.map((c) => ({ kind: c.kind, id: c.id }) as Writable),
      conversation(t),
    ],
  },
  trainer: {
    system: () => TRAINER,
    tables: [...MODEL_TABLES, ...REPORT_TABLES, "report_state", "report_state_filter", "resource"],
    tools: () => [...read, getPageScreenshot, getVisualData],
    writable: (t) => [conversation(t)],
  },
  builder: {
    system: () => BUILDER,
    // The report is its folder's files (the folder tools); the library's reports are read as rows (references).
    tables: [...MODEL_TABLES, ...REPORT_TABLES, "visual_role", "format_catalog", "resource"],
    tools: (t) => [...read, ...FOLDER_TOOLS, ...(t.item ? [] : [createReport])],
    // Only the user's Builder report on screen (its folder; a library report is read only).
    writable: (t) => (t.item?.kind === "report" && row("SELECT 1 FROM report WHERE id = ? AND kind = 'pbix' AND owner_id = ?", t.item.id, t.userId) ? [{ kind: "report", id: t.item.id }] : []),
  },
  scientist: {
    system: () => SCIENTIST,
    tables: [...MODEL_TABLES, ...ANALYSIS_TABLES, "resource"],
    tools: () => [...read, undo, getTableData, importFile],
    writable: (t) => [...own(t, "analysis"), conversation(t)],
  },
  excel: {
    system: () => EXCEL,
    tables: ["workbook", "resource"],
    // The workbook is its file (the Excel tools); documents and models are read to fill it.
    tools: (t) => [sql, describeTables, searchDocuments, readDocument, runDax, ...EXCEL_TOOLS, ...(t.item ? [] : [createWorkbookTool])],
    writable: (t) => [...own(t, "workbook"), conversation(t)],
  },
  presenter: {
    system: () => PRESENTER,
    tables: [...SLIDE_TABLES, "report", "page", "visual", "visual_field", "filter", ...MODEL_TABLES, "analysis", "analysis_table", "resource"],
    // Everything that reads Power BI, the analyses and the documents (the report and analysis tools work on rows, no screen needed).
    tools: () => [...read, undo, getSlideScreenshot, readPowerPoint, getPageScreenshot, getVisualData, getTableData],
    // The presentation on screen, and the user's own layouts (made or changed for it).
    writable: (t) => [...own(t, "presentation"), { owned: true, kinds: ["layout"] }, conversation(t)],
  },
  teams: {
    chatMember: true,
    system: (t) => (t.scope.teams ? teamsPrompt(teamsInfo(t)) : MESSENGER_SETUP),
    tables: ["messenger", "messenger_chat", "messenger_item", ...MODEL_TABLES, "report", "page", "visual", "resource", ...ANALYSIS_TABLES, ...SLIDE_TABLES],
    tools: (t) => {
      if (!t.scope.teams) return [sql, describeTables];
      const caps = t.capabilities ?? ({} as MessengerCapabilities);
      const documents = caps.excel || caps.powerpoint || caps.powerbi;
      return [
        sql, describeTables, searchDocuments, readDocument, ...(caps.dax ? [runDax, getVisualData] : []), ...TEAMS_TOOLS.filter((x) => x !== sendGif || caps.gif),
        ...(documents ? [importMessageFile, attachDocument, undo] : []),
        ...(caps.excel ? [getTableData, ...EXCEL_TOOLS] : []), ...(caps.powerpoint ? [getSlideScreenshot, readPowerPoint] : []),
        ...(caps.powerbi ? [createReport, sendReportPicture, ...FOLDER_TOOLS] : []), ...(!caps.powerbi || caps.powerpoint ? [getPageScreenshot] : []),
      ];
    },
    writable: (t) => {
      // Setting up the assistant in the app: its own rows. In a chat: the documents it makes, and those it made before.
      if (!t.scope.teams) return t.item?.kind === "messenger" ? [{ kind: "messenger", id: t.item.id }] : [];
      const caps = t.capabilities;
      const kinds = [caps?.excel && "analysis", caps?.powerpoint && "presentation"].filter(Boolean) as ("analysis" | "presentation")[];
      // A PowerPoint assistant also makes its owner's layouts, as the Presenter does.
      return [...(kinds.length ? [{ created: true, kinds } as Writable] : []), ...(caps?.powerpoint ? [{ owned: true, kinds: ["layout"] } as Writable] : []), ...t.created.map((c) => ({ kind: c.kind, id: c.id }) as Writable), conversation(t)];
    },
  },
};

function teamsInfo(t: TurnInfo) {
  const m = row<{ name: string; description: string | null; instructions: string | null; mode: string }>("SELECT name, description, instructions, mode FROM messenger WHERE id = ?", t.scope.teams!.messengerId);
  return { name: m?.name ?? "Assistant", description: m?.description ?? "", instructions: m?.instructions ?? "", chat: t.scope.teams!.chat, mode: m?.mode, capabilities: t.capabilities };
}

export const screenAgent = (screen: ScreenId) => {
  const a = AGENTS[screen];
  if (!a) throw new Error(`Unknown screen ${screen}`);
  return a;
};
