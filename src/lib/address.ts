/** What the main screen shows, in its address: the conversation (?c=…), or a project's page and new chat (?p=…). */
export type MainSearch = { c?: string; p?: number };
export const mainSearch = (s: Record<string, unknown>): MainSearch => ({
  ...(typeof s.c === "string" && /^[\w-]{8,64}$/.test(s.c) ? { c: s.c } : {}),
  ...(Number(s.p) > 0 ? { p: Number(s.p) } : {}),
});
