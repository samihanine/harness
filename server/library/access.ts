/**
 * What the assistant may use of the Library in a project (project.excluded: the items unchecked in its settings; all the
 * others, those added later too). Set for the time of a tool call; the user's own screens are not limited.
 */
import { AsyncLocalStorage } from "node:async_hooks";
import type { ProjectRow } from "../projects";

export type ItemKind = "report" | "dataset" | "resource";
const KINDS: ItemKind[] = ["report", "dataset", "resource"];
const current = new AsyncLocalStorage<string>();

/** "report:12, dataset:3" as ids of a kind. */
export const idsOf = (list: string | null | undefined, kind: ItemKind) => [...(list ?? "").matchAll(new RegExp(`\\b${kind}:(\\d+)`, "g"))].map((m) => Number(m[1]));
/** One way to write a list, so that the same choice is the same text. */
const normal = (list: string | null | undefined) => KINDS.flatMap((k) => [...new Set(idsOf(list, k))].sort((a, b) => a - b).map((id) => `${k}:${id}`)).join(", ");

export const withAccess = <T>(p: Pick<ProjectRow, "excluded">, fn: () => T): T => current.run(normal(p.excluded), fn);
/** The items kept out now ("" : none). */
export const excludedNow = () => current.getStore() ?? "";

/** A condition of a WHERE that leaves out the excluded items ("" when there is none). */
export function allowedSql(kind: ItemKind, column = "id", excluded = excludedNow()) {
  const ids = idsOf(excluded, kind);
  return ids.length ? ` AND ${column} NOT IN (${ids.join(", ")})` : "";
}
export const isAllowed = (kind: ItemKind, id: number) => !idsOf(excludedNow(), kind).includes(id);
