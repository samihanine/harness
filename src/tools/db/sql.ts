/**
 * The AI's hands on the app: SQL on the database as the user (server/db/sql.ts: their rows only, writes kept only on
 * the conversation's element, checked, then turned into files and screens), the tables' description, undo.
 */
import { z } from "zod";
import type { ItemRef } from "@shared/types";
import { row, run } from "@server/db";
import { columnsOf, lastBatch, resultText, runSql, TABLES, undoWithEffects, type ElementKind } from "@server/db/sql";
import { TABLE_DOCS } from "@/prompts/tables";
import { tool, type ToolContext } from "../tool";

/** Runs statements as the conversation's user, with its writable scope. */
export const sqlOf = (ctx: ToolContext, statements: string[], maxRows?: number) =>
  runSql(statements, { userId: ctx.userId, conversationId: ctx.conversation.id, writable: ctx.writable, maxRows, status: ctx.status, effect: ctx.effect, browser: ctx.browser });

/** The conversation now works on this element (created by it): it may change it, the screen shows it. */
export function adoptItem(ctx: ToolContext, item: ItemRef) {
  if (ctx.conversation.screen !== "teams") ctx.item = item;
  ctx.writable.push({ kind: item.kind as ElementKind, id: item.id });
  // Kept with the conversation: a Teams chat changes its documents again in later answers.
  const was = row<{ created: string | null }>("SELECT created FROM conversation WHERE id = ?", ctx.conversation.id)?.created;
  run("UPDATE conversation SET created = ? WHERE id = ?", [...new Set([...(was ? was.split(/,\s*/) : []), `${item.kind}:${item.id}`])].join(", "), ctx.conversation.id);
  ctx.effect("item", item);
}

const TOP = ["report", "presentation", "analysis"] as const;

export const sql = tool({
  name: "sql",
  description:
    "Run SQL statements on the app's SQLite database, in order, in ONE transaction (all kept or none): SELECT to read, INSERT / UPDATE / DELETE to change. Only the rows of this conversation's element can be changed (and its state rows); everything else is read only. Several statements per call: read everything you need in one call, then make the whole change in one call. A change is checked (names against the model, format names, places, uses) and refused with the reason; once kept, the files and the screen follow (a report is written to Power BI, slides are drawn, tables computed).",
  args: z.object({
    statements: z.array(z.string().min(1)).min(1).max(60).describe("SQLite statements, one per item (no BEGIN / COMMIT)."),
    max_rows: z.number().int().min(1).max(2000).optional().describe("Rows shown per SELECT (default 200)."),
  }),
  async run(a, ctx) {
    const r = await sqlOf(ctx, a.statements, a.max_rows);
    // A presentation or analysis created here (a screen without one yet, or a Teams answer) becomes the conversation's.
    for (const c of r.changes)
      if (c.op === "insert" && (TOP as readonly string[]).includes(c.table) && !(ctx.item?.kind === c.table && ctx.item.id === c.after?.id)) adoptItem(ctx, { kind: c.table as ItemRef["kind"], id: c.after!.id });
    return resultText(r);
  },
});

/** A table's columns as the AI reads them: name, type, NOT NULL / default, link, and what it holds. */
export function tableText(name: string) {
  const doc = TABLE_DOCS[name];
  const hidden = new Set(TABLES[name]?.hidden ?? []);
  const cols = columnsOf(name).filter((c) => !hidden.has(c.name));
  const lines = cols.map((c) => {
    const bits = [c.type || "ANY", c.pk ? "PRIMARY KEY" : "", c.notnull && !c.pk ? "NOT NULL" : "", c.dflt_value !== null ? `default ${c.dflt_value.length > 40 ? "(made for you)" : c.dflt_value}` : ""].filter(Boolean).join(" ");
    const about = doc?.columns?.[c.name];
    return `  ${c.name} ${bits}${about ? ` — ${about}` : ""}`;
  });
  return `${name}${TABLES[name]?.readOnly ? " (read only)" : ""}: ${doc?.table ?? ""}\n${lines.join("\n")}`;
}

export const describeTables = tool({
  name: "describe_tables",
  description: "The columns of tables (type, NOT NULL, default, what each holds) and what a row is. Without names: every table with its one-line purpose, by group.",
  args: z.object({ tables: z.array(z.string()).max(30).optional() }),
  async run(a) {
    if (!a.tables?.length) {
      const groups = new Map<string, string[]>();
      for (const name of Object.keys(TABLES)) {
        const d = TABLE_DOCS[name];
        const g = d?.group ?? "other";
        groups.set(g, [...(groups.get(g) ?? []), `- ${name}${TABLES[name].readOnly ? " (read only)" : ""}: ${(d?.table ?? "").split(/(?<=\.)\s/)[0]}`]);
      }
      return [...groups].map(([g, l]) => `## ${g}\n${l.join("\n")}`).join("\n\n");
    }
    const unknown = a.tables.filter((t) => !TABLES[t]);
    if (unknown.length) throw new Error(`No table ${unknown.join(", ")}. Tables: ${Object.keys(TABLES).join(", ")}.`);
    return a.tables.map(tableText).join("\n\n");
  },
});

export const undo = tool({
  name: "undo",
  description: "Put back your last kept change of this conversation (one sql call), as it was before. Call it again to go back further.",
  args: z.object({}),
  changes: true,
  async run(_, ctx) {
    const batch = lastBatch(ctx.conversation.id);
    if (!batch) return "Nothing to undo in this conversation.";
    const r = await undoWithEffects(batch, { userId: ctx.userId, conversationId: ctx.conversation.id, status: ctx.status, effect: ctx.effect, browser: ctx.browser });
    return [`Undone: ${r.rows} row change(s) put back.`, ...r.notes].join("\n");
  },
});
