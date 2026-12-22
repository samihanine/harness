/**
 * The Library's layouts changed in SQL: a built-in one is copied, not changed; elements' options are JSON; each key is
 * used once. The screens showing them draw again.
 */
import type { Database } from "bun:sqlite";
import { onChange } from "../db/sql";

const one = <T>(conn: Database, sqlText: string, ...p: any[]) => (conn.query(sqlText).get(...p) as T | null) ?? undefined;

onChange("layout", {
  check: (conn, changes) => {
    for (const c of changes) {
      const layoutId = c.table === "layout" ? (c.after ?? c.before)!.id : (c.after ?? c.before)!.layout_id;
      const l = one<{ builtin: number; owner_id: number | null }>(conn, "SELECT builtin, owner_id FROM main.layout WHERE id = ?", layoutId);
      if (l?.builtin) throw new Error(`layout ${layoutId} is built in: copy it (a new layout and its elements) to change it.`);
      const a = c.after;
      if (c.table === "layout_element" && a) {
        if (a.options) {
          try {
            JSON.parse(a.options);
          } catch {
            throw new Error(`layout_element ${a.id}: options must be JSON, got ${String(a.options).slice(0, 80)}`);
          }
        }
        if (a.parent_id && !one(conn, "SELECT 1 FROM main.layout_element WHERE id = ? AND layout_id = ? AND type = 'items'", a.parent_id, a.layout_id)) throw new Error(`layout_element ${a.id}: parent ${a.parent_id} must be an items element of the same layout.`);
      }
      if (c.table === "layout" && a && one(conn, "SELECT 1 FROM main.layout WHERE key = ? AND id <> ? AND (public = 1 OR owner_id = ?)", a.key, a.id, a.owner_id)) throw new Error(`layout key "${a.key}" is already used: choose another.`);
    }
  },
  apply: async (changes, ctx) => void ctx.effect?.("layout", { ids: [...new Set(changes.map((c) => c.element!.id))] }),
});
