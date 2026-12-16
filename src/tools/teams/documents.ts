/**
 * Documents made in a Teams answer: a file sent in the chat taken into the app (an Excel / CSV sheet as an analysis's
 * raw source, a .pbix as a Builder report's folder), then changed like on the screens, and attached to the answer as the
 * file made from it (.xlsx with CUBE formulas, .pptx, .pbix). Only the documents of this chat can be changed.
 */
import { z } from "zod";
import { row } from "@server/db";
import { saveFile } from "@server/files";
import { importFile } from "@server/analysis/sources";
import { serverReportFromPbix } from "@server/folders/report";
import { createWorkbook, loadBook, outlineBook } from "@server/workbook/engine";
import { teamsApi } from "@server/teams/api";
import { tool, type ToolContext } from "../tool";
import { adoptItem } from "../db/sql";
import { chatOf } from "./teams";

export type AttachmentKind = "report" | "presentation" | "analysis" | "workbook";
const CAPABILITY: Record<AttachmentKind, "powerbi" | "powerpoint" | "excel"> = { report: "powerbi", presentation: "powerpoint", analysis: "excel", workbook: "excel" };

/** Whether this conversation may change the element (made in this chat). */
const ofThisChat = (ctx: ToolContext, kind: string, id: number) => ctx.writable.some((w) => "kind" in w && w.kind === kind && Number(w.id) === id);

export const importMessageFile = tool({
  name: "import_message_file",
  description:
    "Take a file sent in the chat into the app to work on it whole: an Excel file to change ITSELF (its data, formulas, sheets, formats: `edit: true`) becomes a workbook changed with excel_outline / read_excel / edit_excel and sent back with attach_document kind workbook; an Excel / CSV sheet to analyse becomes a raw source of an analysis (a new one titled `title`, or analysis_id of this chat) — a SQL table raw_<source id> with all its rows, then analysis tables on it; a .pbix becomes a Builder report (a folder of PBIR files: changed with report_outline / write_report_files / add_report_visuals, sent back with attach_document).",
  args: z.object({ message_id: z.string(), filename: z.string().optional(), sheet: z.string().optional(), title: z.string().max(150).optional(), analysis_id: z.number().int().optional(), edit: z.boolean().optional().describe("An .xlsx to change itself (not to analyse): it becomes a workbook.") }),
  changes: true,
  async run(a, ctx) {
    const api = teamsApi();
    if (!api.attachment) throw new Error("Teams attachments are unavailable.");
    const file = await api.attachment(chatOf(ctx), a.message_id, a.filename, /\.(xlsx|xlsm|csv|pbix)$/i);
    if (/\.pbix$/i.test(file.name)) {
      ctx.status("Reading the report…");
      const id = await serverReportFromPbix(file.data, (a.title ?? file.name).replace(/\.pbix$/i, ""), ctx.status);
      adoptItem(ctx, { kind: "report", id });
      return `Builder report ${id} made from "${file.name}" (message ${a.message_id}): report_outline, change it (write_report_files, add_report_visuals), preview_report, then attach_document kind report id ${id}.`;
    }
    if (a.edit && /\.(xlsx|xlsm)$/i.test(file.name)) {
      const id = await createWorkbook(a.title ?? file.name, ctx.userId, file.data);
      adoptItem(ctx, { kind: "workbook", id });
      return `Workbook ${id} made from "${file.name}" (message ${a.message_id}): excel_outline, change it with edit_excel (data, formulas, sheets, formats), then attach_document kind workbook id ${id}.\n${outlineBook(await loadBook(id))}`;
    }
    let analysisId = a.analysis_id;
    if (analysisId && !ofThisChat(ctx, "analysis", analysisId)) throw new Error(`Analysis ${analysisId} was not made in this chat.`);
    if (!analysisId) {
      analysisId = row<{ id: number }>("INSERT INTO analysis (title, owner_id) VALUES (?, ?) RETURNING id", a.title ?? file.name.replace(/\.\w+$/, ""), ctx.userId)!.id;
      adoptItem(ctx, { kind: "analysis", id: analysisId });
    }
    const stored = await saveFile(file.data, file.name, /\.csv$/i.test(file.name) ? "text/csv" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    const sourceId = await importFile(analysisId, stored.id, a.sheet);
    const s = row<{ raw_table: string; row_count: number; columns: string }>("SELECT raw_table, row_count, columns FROM source WHERE id = ?", sourceId)!;
    return `Analysis ${analysisId}: source ${sourceId} = table ${s.raw_table} (${s.row_count} rows; columns ${s.columns}). Make its tables with sql (analysis_table with source_id ${sourceId}, analysis_column…), check them with get_table_data, then attach_document kind analysis id ${analysisId}.`;
  },
});

export const attachDocument = tool({
  name: "attach_document",
  description: "Attach a document of this chat to your answer, as the file made from it now: an analysis (.xlsx: its tables with CUBE formulas connected to Power BI), a workbook (the .xlsx sent, as you changed it), a presentation (.pptx) or a Builder report (.pbix). A file is sent only with the answer that calls this.",
  args: z.object({ kind: z.enum(["report", "presentation", "analysis", "workbook"]), id: z.number().int() }),
  changes: true,
  async run(a, ctx) {
    const capabilities = (ctx.conversation.scratch.capabilities ?? {}) as Record<string, boolean>;
    if (!capabilities[CAPABILITY[a.kind]]) throw new Error(`The ${CAPABILITY[a.kind]} capability is off for this assistant.`);
    if (!ofThisChat(ctx, a.kind, a.id)) throw new Error(`${a.kind} ${a.id} was not made in this chat: only its own documents are sent.`);
    const name = row<{ name: string }>(`SELECT ${a.kind === "report" || a.kind === "workbook" ? "name" : "title"} AS name FROM ${a.kind} WHERE id = ?`, a.id)?.name;
    if (!name) throw new Error(`No ${a.kind} ${a.id}.`);
    ctx.effect("attachment", { kind: a.kind, id: a.id });
    return `"${name}.${a.kind === "report" ? "pbix" : a.kind === "presentation" ? "pptx" : "xlsx"}" will be attached to this answer.`;
  },
});
