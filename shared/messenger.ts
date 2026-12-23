export type MessengerCapabilities = { dax: boolean; gif: boolean; excel: boolean; powerpoint: boolean; powerbi: boolean; /** Reads the project's own files. */ files: boolean };
/** A Teams chat watched by an assistant (the assistant's settings and hourly limit are shared by all its chats). */
export type MessengerChat = { id: string; name?: string; /** Its messages are answered (else only shown). */ enabled?: boolean };

/** A linked chat as the sidebar shows it (`id`: its row). */
export type LinkedChat = { id: number; messengerId: number; projectId: number; name: string; enabled: boolean; answering: boolean; error?: string };
/** A message as Teams has it: its HTML, its files, the message it quotes. */
export type ChatMessage = { id: string; at: string; from: string; mine: boolean; /** Sent by the assistant. */ assistant: boolean; html: string; edited?: boolean; files: { name: string; url?: string }[]; quote?: { from: string; text: string } };
/** A Teams assistant as its rows say (messenger, messenger_chat); its project gives its instructions and its Library items. */
export type MessengerConfig = {
  enabled: boolean;
  chats: MessengerChat[];
  name: string;
  description: string;
  instructions: string;
  maxPerHour: number;
  checkSeconds: number;
  mode: "relevant" | "all" | "mentions";
  audience: "all" | "self";
  capabilities: MessengerCapabilities;
};

export const DEFAULT_MESSENGER: MessengerConfig = {
  enabled: true, chats: [], name: "Assistant",
  description: "The team's data assistant: it knows the reports, the models and the documents, and answers questions about the figures.",
  instructions: "", maxPerHour: 20, checkSeconds: 8,
  mode: "all", audience: "all",
  capabilities: { dax: true, gif: true, excel: false, powerpoint: false, powerbi: false, files: false },
};
