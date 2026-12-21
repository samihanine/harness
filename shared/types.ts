/** Types shared by the browser and the server: what a chat request carries and the events it streams back. */
import type { ComputerFolder, Viewer } from "./tabs";

/** A Power BI item: `appId` when opened from a Power BI app, `groupId` its workspace (none: My workspace). */
export type Ref = { id: string; groupId?: string; appId?: string };
/** What the user may do with a report: see it, or read and change its definition. */
export type ReportAccess = "view" | "edit";
/** A report or a model as Power BI describes it (server/pbi/resolve.ts). */
export type ReportRef = Ref & { name: string; datasetId?: string; datasetGroupId?: string; access?: ReportAccess; webUrl?: string };
export type DatasetRef = Ref & { name: string; access?: "view" | "edit" };

export type ScreenId = "chat" | "trainer" | "builder" | "scientist" | "excel" | "presenter" | "teams";

/** An element of the database a screen works on (src/prompts/tables.ts says what each is). */
export type ItemKind = "report" | "dataset" | "presentation" | "analysis" | "messenger" | "layout" | "resource" | "workbook";
export type ItemRef = { kind: ItemKind; id: number };

/** A file sent to the server (image for the AI, Excel / CSV for the Data Scientist, PowerPoint for the Presenter). */
export type FileRef = { id: string; name: string; type: string; size: number };

/**
 * What a message is about, sent with it: the element it may change (`item`: the screen's report, presentation,
 * analysis…), the library items it may only read (`inspirations`), the documents given whole (`resources`), files
 * attached. Everything else the AI reads in the database.
 */
export type ChatScope = {
  item?: ItemRef;
  inspirations?: ItemRef[];
  resources?: number[];
  files?: FileRef[];
  /** The general chat: its viewer's tabs, and the folders of the computer the user opened (by name). */
  viewer?: Viewer;
  folders?: ComputerFolder[];
  /** Teams: the assistant and the chat it answers in. */
  teams?: { messengerId: number; chat: string; chatId: string };
};

export type AskQuestion = { question: string; options: string[]; multiple?: boolean };

/** Streamed by POST /api/chat (one JSON per SSE message). */
export type ChatEvent =
  | { type: "start"; runId: string; model: string }
  | { type: "text"; text: string }
  | { type: "status"; label: string }
  | { type: "tool"; id: string; name: string; args: unknown; status: "running" | "done" | "error"; result?: string; images?: number; ms?: number }
  /** A tool the browser runs (it holds the embedded report): answered with POST /api/chat/tool-result. */
  | { type: "client_tool"; callId: string; name: string; args: unknown }
  | { type: "ask"; message?: string; questions: AskQuestion[] }
  /** Something changed that the screen shows: `doc` (the new document), `reload` (the report was saved)… */
  | { type: "effect"; name: string; data?: unknown }
  | { type: "done"; usage?: { input: number; output: number } }
  | { type: "error"; error: string };

/** What the browser keeps of a conversation (IndexedDB) and shows. */
export type ChatItem =
  | { kind: "user"; text: string; files?: FileRef[] }
  | { kind: "assistant"; text: string; tools: { id: string; name: string; args: unknown; status: "running" | "done" | "error"; result?: string; images?: number; ms?: number }[]; ask?: { message?: string; questions: AskQuestion[] }; error?: string; running?: boolean; /** Files the assistant sent with its answer. */ files?: FileRef[] };

export type ChatRequest = {
  conversationId: string;
  screen: ScreenId;
  message: string;
  files?: FileRef[];
  scope: ChatScope;
  /** The conversation so far as text, used when the server no longer holds it (restarted). */
  transcript?: string;
};

/* --------------------------------- Settings -------------------------------- */

export type Provider = "anthropic" | "maia" | "maia-web" | "claude-code";

/** Public view of the settings: secrets are never sent to the browser, only whether they are set. */
export type PublicSettings = {
  general: { primaryColor: string; screens: Record<ScreenId, boolean>; mascot: boolean; language?: string };
  ai: {
    provider: Provider;
    model: string;
    effort: "low" | "medium" | "high";
    maxSteps: number;
    anthropic: { keySet: boolean };
    maia: { url: string; clientIdSet: boolean; clientSecretSet: boolean; maison: string; useCaseId: string; environment: string };
    /** MAIA web (maia.lvmh.com API): whether tokens are pasted, when they expire, whose they are. */
    maiaWeb: { envSet: boolean; expiresAt?: number; user?: string };
    claudeCode: { baseUrl: string; headers: string; keyHelper: string; keySet: boolean };
  };
  powerbi: { maxRows: number; timeoutMs: number; concurrency: number; cacheMs: number };
  /** Confluence (pages as documents): its address and email; whether the API token is set. */
  confluence: { url: string; email: string; keySet: boolean };
  /** Settings given by the .env file (the values a reset goes back to). */
  env: string[];
};

/** A change of the settings from the browser: secrets may be written, never read. */
export type SettingsPatch = {
  general?: Partial<PublicSettings["general"]>;
  ai?: Partial<Omit<PublicSettings["ai"], "anthropic" | "maia" | "maiaWeb" | "claudeCode">> & {
    anthropicKey?: string;
    maia?: Partial<{ url: string; clientId: string; clientSecret: string; maison: string; useCaseId: string; environment: string }>;
    /** The pasted .env text (VITE_MAIA_BEARER=…, VITE_MAIA_TOKENID=…). */
    maiaWeb?: { env?: string };
    claudeCode?: Partial<{ baseUrl: string; headers: string; keyHelper: string; key: string }>;
  };
  powerbi?: Partial<PublicSettings["powerbi"]>;
  confluence?: Partial<{ url: string; email: string; key: string }>;
};

export const SCREENS: ScreenId[] = ["chat", "trainer", "builder", "scientist", "excel", "presenter", "teams"];


