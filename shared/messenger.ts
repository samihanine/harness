export type MessengerCapabilities = { dax: boolean; gif: boolean; excel: boolean; powerpoint: boolean; powerbi: boolean };
/** A Teams chat watched by an assistant (the assistant's settings and hourly limit are shared by all its chats). */
export type MessengerChat = { id: string; name?: string };
/** A Teams assistant as its rows say (messenger, messenger_chat, messenger_item): what it works with are library ids. */
export type MessengerConfig = {
  enabled: boolean;
  chats: MessengerChat[];
  name: string;
  description: string;
  instructions: string;
  resourceIds: number[];
  reportIds: number[];
  datasetIds: number[];
  maxPerHour: number;
  checkSeconds: number;
  mode: "relevant" | "all" | "mentions";
  audience: "all" | "self";
  capabilities: MessengerCapabilities;
};

export const DEFAULT_MESSENGER: MessengerConfig = {
  enabled: false, chats: [], name: "Assistant",
  description: "The team's data assistant: it knows the reports, the models and the documents, and answers questions about the figures.",
  instructions: "", resourceIds: [], reportIds: [], datasetIds: [], maxPerHour: 20, checkSeconds: 8,
  mode: "all", audience: "all",
  capabilities: { dax: true, gif: true, excel: false, powerpoint: false, powerbi: false },
};
