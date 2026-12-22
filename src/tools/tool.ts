/**
 * Every tool the AI uses is a file of src/tools: its name, what it does (the model reads it), its
 * arguments (zod) and its code. Tools run on the server (`run`); a few act on what the browser shows
 * (the embedded report): those call a browser action with `ctx.browser(...)` (src/tools/browser/).
 */
import { z } from "zod";
import type { Approval, ChatScope, ScreenId } from "@shared/types";
import type { Writable } from "@server/db/sql";
import type { ProjectRow } from "@server/projects";

export type ToolImage = { mediaType: string; data: string };
/** A text, or a text with pictures (a screenshot) the model sees. */
export type ToolOutput = string | { text: string; images?: ToolImage[] };

/** What a conversation keeps on the server between messages. */
export type ConversationState = {
  id: string;
  screen: ScreenId;
  /** Free room for the tools (the viewer as the assistant left it, what was read…). */
  scratch: Record<string, any>;
};

export type ToolContext = {
  /** The user the conversation runs as (their rows, their Microsoft tokens). */
  userId: number;
  scope: ChatScope;
  /** The folder the conversation works in: every path of a file tool is inside it (server/projects). */
  project: ProjectRow;
  /** What SQL may change in this conversation (server/db/sql.ts). */
  writable: Writable[];
  conversation: ConversationState;
  /** Runs an action in the user's browser (it holds the embedded report) and returns its result. */
  browser: (action: string, args?: Record<string, unknown>) => Promise<any>;
  /** Asks the user before something they must agree to; throws when they refuse. */
  approve: (a: Approval) => Promise<void>;
  /** Tells the screen something changed (`files`: paths of the project; `tab`: a file to open; `reload`: a report drawn again…). */
  effect: (name: string, data?: unknown) => void;
  status: (label: string) => void;
  signal: AbortSignal;
};

export type Tool = {
  name: string;
  description: string;
  args: z.ZodObject;
  /** It changes something: calls before it in the same reply are finished first. */
  changes?: boolean;
  run: (args: any, ctx: ToolContext) => Promise<ToolOutput>;
};

export const tool = <S extends z.ZodObject>(t: { name: string; description: string; args: S; changes?: boolean; run: (args: z.infer<S>, ctx: ToolContext) => Promise<ToolOutput> }): Tool => t as Tool;

/** Base64 of bytes. */
export const base64 = (bytes: ArrayBuffer | Uint8Array) => Buffer.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)).toString("base64");

/** A JSON value as short text for the model. */
export const json = (value: unknown, max = 60_000) => {
  const text = JSON.stringify(value, null, 1);
  return text.length > max ? `${text.slice(0, max)}\n…[cut at ${max} characters: ask for a smaller part]` : text;
};
