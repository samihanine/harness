/**
 * The two agents: the app's chat (everything the app does, on the files of the conversation's folder), and an assistant
 * answering in Teams chats (reads, and makes documents in its own folder when allowed). Each has its system prompt, its
 * tools and the Library's tables its prompt describes.
 */
import type { ChatScope, ScreenId } from "@shared/types";
import type { MessengerCapabilities } from "@shared/messenger";
import type { Writable } from "../db/sql";
import type { Tool } from "@/tools/tool";
import { askUser } from "@/tools/common/ask-user";
import { describeTables, sql, undo } from "@/tools/db/sql";
import { readDocument, searchDocuments } from "@/tools/documents/documents";
import { runDax } from "@/tools/powerbi/run-dax";
import { getReportScreenshot } from "@/tools/powerbi/screenshot";
import { getVisualData } from "@/tools/powerbi/visual-data";
import { getReportView, reportLink, setReportView } from "@/tools/powerbi/report-view";
import { daxPerformance, daxStudio, visualPerformance } from "@/tools/powerbi/performance";
import { reportAudience } from "@/tools/powerbi/audience";
import { copyLayout, getSlideScreenshot, readPowerPoint } from "@/tools/presenter/presenter";
import { checkAnalysis, queryFiles } from "@/tools/analysis/analysis";
import { TEAMS_TOOLS, sendGif, sendReportPicture } from "@/tools/teams/teams";
import { attachDocument, importMessageFile } from "@/tools/teams/documents";
import { projectFiles } from "@/tools/teams/project-files";
import { FOLDER_TOOLS } from "@/tools/folder/report-files";
import { EXCEL_TOOLS } from "@/tools/excel/excel";
import { editFile, FILE_TOOLS, listFiles, readFile, searchFiles, undoChanges, writeFile } from "@/tools/files/files";
import { closeTabsTool, openTabTool } from "@/tools/files/viewer";
import { openSharePoint } from "@/tools/files/sharepoint";
import { createDocumentTool, exportDocumentTool } from "@/tools/files/documents";
import { CHAT } from "@/prompts/chat";
import { teamsPrompt } from "@/prompts/teams";
import { row } from "../db";

/** What a turn knows to choose its tools. */
export type TurnInfo = { conversationId: string; userId: number; scope: ChatScope; capabilities?: MessengerCapabilities };

export type ScreenAgent = {
  system: (t: TurnInfo) => string;
  tools: (t: TurnInfo) => Tool[];
  /** The rows sql may change. */
  writable: (t: TurnInfo) => Writable[];
  /** The tables its prompt describes. */
  tables: string[];
};

const MODEL_TABLES = ["dataset", "model_table", "model_column", "measure", "relationship", "hierarchy"];
const REPORT_TABLES = ["report", "page", "visual", "visual_field", "visual_property", "page_property", "filter", "bookmark", "report_measure"];
const read = [sql, describeTables, runDax, searchDocuments, readDocument];

const AGENTS: Record<ScreenId, ScreenAgent> = {
  chat: {
    system: () => CHAT,
    tables: [...MODEL_TABLES, ...REPORT_TABLES, "layout", "resource"],
    tools: () => [
      askUser, ...read, undo, ...FILE_TOOLS, openSharePoint, openTabTool, closeTabsTool, createDocumentTool, exportDocumentTool,
      getReportView, setReportView, reportLink, getReportScreenshot, getVisualData, reportAudience, visualPerformance, daxPerformance, daxStudio, ...FOLDER_TOOLS,
      ...EXCEL_TOOLS, queryFiles, checkAnalysis, getSlideScreenshot, copyLayout, readPowerPoint,
    ],
    writable: () => [{ owned: true, kinds: ["layout"] }],
  },
  teams: {
    system: (t) => teamsPrompt(teamsInfo(t)),
    tables: [...MODEL_TABLES, "report", "page", "visual", "layout", "resource"],
    // Other people write to it: no script, nothing deleted, nothing changed in the Library.
    tools: (t) => {
      const caps = t.capabilities ?? ({} as MessengerCapabilities);
      const documents = caps.excel || caps.powerpoint || caps.powerbi;
      return [
        sql, describeTables, searchDocuments, readDocument, ...(caps.dax ? [runDax, getVisualData] : []), ...TEAMS_TOOLS.filter((x) => x !== sendGif || caps.gif),
        getReportScreenshot, ...(caps.files ? [projectFiles] : []),
        ...(documents ? [importMessageFile, attachDocument, createDocumentTool, listFiles, readFile, searchFiles, writeFile, editFile, undoChanges] : []),
        ...(caps.excel ? [...EXCEL_TOOLS, queryFiles, checkAnalysis] : []), ...(caps.powerpoint ? [getSlideScreenshot, copyLayout, readPowerPoint, reportLink] : []),
        ...(caps.powerbi ? [sendReportPicture, ...FOLDER_TOOLS] : []),
      ];
    },
    writable: () => [],
  },
};

function teamsInfo(t: TurnInfo) {
  const m = row<{ name: string; description: string | null; instructions: string | null; mode: string }>("SELECT name, description, instructions, mode FROM messenger WHERE id = ?", t.scope.teams?.messengerId ?? 0);
  return { name: m?.name ?? "Assistant", description: m?.description ?? "", instructions: m?.instructions ?? "", chat: t.scope.teams?.chat, mode: m?.mode, capabilities: t.capabilities };
}

export const screenAgent = (screen: ScreenId) => {
  const a = AGENTS[screen];
  if (!a) throw new Error(`Unknown screen ${screen}`);
  return a;
};
