/** Types shared by the browser and the server: what a chat request carries and the events it streams back. */
import type { Viewer } from "./tabs";

/** A Power BI item: `appId` when opened from a Power BI app, `groupId` its workspace (none: My workspace). */
export type Ref = { id: string; groupId?: string; appId?: string };
/** What the user may do with a report: see it, or read and change its definition. */
export type ReportAccess = "view" | "edit";
/** A report or a model as Power BI describes it (server/pbi/resolve.ts). */
export type ReportRef = Ref & { name: string; datasetId?: string; datasetGroupId?: string; access?: ReportAccess; webUrl?: string };
export type DatasetRef = Ref & { name: string; access?: "view" | "edit" };

/** Where a conversation takes place: the app's chat, or a Teams chat an assistant answers in. */
export type ScreenId = "chat" | "teams";

/** An element of the database (src/prompts/tables.ts says what each is). */
export type ItemKind = "report" | "dataset" | "messenger" | "layout" | "resource";
export type ItemRef = { kind: ItemKind; id: number };

/** A file sent to the server with a message (copied into the conversation's folder). */
export type FileRef = { id: string; name: string; type: string; size: number };

/** What a message comes with: the tabs open next to the chat, and in Teams the assistant and what it works with. */
export type ChatScope = {
  viewer?: Viewer;
  teams?: { messengerId: number; chat: string; chatId: string };
  /** Teams: the reports and models the assistant works with, its documents (resource ids). */
  inspirations?: ItemRef[];
  resources?: number[];
};

/** What the assistant asks the user before doing it: a script to run, files to delete. */
export type Approval = { kind: "script" | "delete" | "action"; title: string; /** The script, the files… */ detail?: string; language?: string };

export type AskQuestion = { question: string; options: string[]; multiple?: boolean };

/** Streamed by POST /api/chat (one JSON per SSE message). */
export type ChatEvent =
  | { type: "start"; runId: string; model: string }
  | { type: "text"; text: string }
  | { type: "status"; label: string }
  | { type: "tool"; id: string; name: string; args: unknown; status: "running" | "done" | "error"; result?: string; images?: number; ms?: number }
  /** A tool the browser runs (it holds the embedded report): answered with POST /api/chat/tool-result. */
  | { type: "client_tool"; callId: string; name: string; args: unknown }
  /** The assistant waits for the user's go-ahead: answered with POST /api/chat/tool-result (result: approved). */
  | { type: "approval"; callId: string; approval: Approval }
  | { type: "ask"; message?: string; questions: AskQuestion[] }
  /** Something changed that the screen shows: `files` (paths of the project), `tab` (a file to open), `reload` (a report drawn again)… */
  | { type: "effect"; name: string; data?: unknown }
  | { type: "done"; usage?: { input: number; output: number } }
  | { type: "error"; error: string };

/** A conversation as it is kept (message rows) and shown. */
export type ChatItem =
  | { kind: "user"; text: string; /** Files attached (their paths in the conversation's folder once sent). */ files?: (FileRef & { path?: string })[] }
  | { kind: "assistant"; text: string; tools: { id: string; name: string; args: unknown; status: "running" | "done" | "error"; result?: string; images?: number; ms?: number }[]; ask?: { message?: string; questions: AskQuestion[] }; error?: string; running?: boolean; /** Files of the project the turn made or changed. */ changed?: string[] };

export type ChatRequest = {
  conversationId: string;
  screen: ScreenId;
  message: string;
  files?: FileRef[];
  scope: ChatScope;
  /** A new conversation's project (none: a folder of its own). */
  projectId?: number;
  /** The conversation so far as text, used when the server no longer holds it (restarted). */
  transcript?: string;
};

/* --------------------------------- Settings -------------------------------- */

export type Provider = "anthropic" | "maia" | "maia-web" | "claude-code";

/** Public view of the settings: secrets are never sent to the browser, only whether they are set. */
export type PublicSettings = {
  general: { primaryColor: string; mascot: boolean };
  ai: {
    provider: Provider;
    model: string;
    effort: "low" | "medium" | "high";
    maxSteps: number;
    /** Scripts the assistant writes: asked before each one, or run at once. */
    scripts: "ask" | "allow";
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



