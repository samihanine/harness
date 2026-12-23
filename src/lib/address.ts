/** What the main screen shows, in its address: the conversation (?c=…), a project's page and new chat (?p=…), or a Teams chat
 * linked to a project (?t=…). */
export type MainSearch = { c?: string; p?: number; t?: number };
export const mainSearch = (s: Record<string, unknown>): MainSearch => ({
  ...(typeof s.c === "string" && /^[\w-]{8,64}$/.test(s.c) ? { c: s.c } : {}),
  ...(Number(s.p) > 0 ? { p: Number(s.p) } : {}),
  ...(Number(s.t) > 0 ? { t: Number(s.t) } : {}),
});
