/**
 * Library items (semantic models, resources, reports' own row) and the other things a user owns, changed in SQL (the
 * Library's grid, an assistant): what is read from Power BI or SharePoint is not written — only the name, the
 * description and who sees it. Teams assistants: their settings take effect at once.
 */
import { onChange, type Change } from "../db/sql";

const EDITABLE: Record<string, string[]> = {
  dataset: ["name", "description", "public"],
  resource: ["name", "description", "public"],
  report: ["name", "description", "public"],
};

function onlyEditable(changes: Change[]) {
  for (const c of changes) {
    const allowed = EDITABLE[c.table];
    if (!allowed) continue;
    if (c.op === "insert") throw new Error(`A ${c.table === "dataset" ? "semantic model" : c.table} is added by its link (Library › Add), not in SQL.`);
    if (c.op !== "update") continue;
    const changed = Object.keys(c.after!).filter((k) => JSON.stringify(c.after![k]) !== JSON.stringify(c.before![k]) && k !== "updated_at");
    const bad = changed.filter((k) => !allowed.includes(k));
    if (bad.length) throw new Error(`${c.table} ${c.after!.id}: ${bad.join(", ")} cannot be changed (read from ${c.table === "resource" ? "SharePoint" : "Power BI"}: refresh it instead); only ${allowed.join(", ")}.`);
  }
}

onChange("dataset", { check: (_conn, changes) => onlyEditable(changes) });
onChange("resource", { check: (_conn, changes) => onlyEditable(changes) });
onChange("report", { check: (_conn, changes) => onlyEditable(changes.filter((c) => c.table === "report" && (c.op === "insert" || c.before?.kind !== "pbix"))) });
onChange("messenger", {
  apply: async (changes, ctx) => {
    const { reloadMessengers } = await import("../teams/bot");
    reloadMessengers();
    ctx.effect?.("messenger", { ids: [...new Set(changes.map((c) => c.element!.id))] });
  },
});
