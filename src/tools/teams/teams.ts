/**
 * The Teams assistant's own tools: earlier messages of the chat, the files and pictures people sent (read by kind), a
 * picture of a report page (charts and tables are real Power BI visuals), and a GIF of the mascot sent with the answer.
 */
import { z } from "zod";
import { messageText, teamsApi } from "@server/teams/api";
import { kindOf, readFile, type ReadOutput } from "@server/teams/attachments";
import { EXPRESSIONS, gifKey, OUTFIT_NAMES, OUTFITS } from "@server/teams/moods";
import { kindOf as documentKind } from "@shared/files";
import { inProject } from "@server/projects";
import { reportPicture, which } from "../powerbi/screenshot";
import { viewFilter } from "../powerbi/view-filter";
import { base64, tool, type ToolContext } from "../tool";

export const chatOf = (ctx: ToolContext) => {
  const id = ctx.scope.teams?.chatId;
  if (!id) throw new Error("No Teams chat.");
  return id;
};

export const readChat = tool({
  name: "read_chat",
  description: "Earlier messages of the Teams chat (the latest first is not needed: you already have the last ones): up to 50, oldest first, with their ids.",
  args: z.object({ count: z.number().int().min(1).max(50).optional() }),
  async run(a, ctx) {
    const list = (await teamsApi().messages(chatOf(ctx), a.count ?? 30)).filter((m) => m.messageType === "message").reverse();
    return list.map((m) => `(${m.id}) [${m.createdDateTime.slice(0, 16).replace("T", " ")}] ${m.from?.user?.displayName ?? "?"}: ${messageText(m).slice(0, 1500)}${m.attachments?.length ? ` [attachments: ${m.attachments.map((x) => x.name ?? x.contentType).join(", ")}]` : ""}`).join("\n");
  },
});

export const lookAtMessage = tool({
  name: "look_at_message",
  description: "See the pictures pasted in a message of the chat (by its id): a screenshot of a report, a chart… (files attached to a message are read with read_attachment).",
  args: z.object({ message_id: z.string() }),
  async run(a, ctx) {
    const api = teamsApi();
    const m = (await api.messages(chatOf(ctx), 50)).find((x) => x.id === a.message_id);
    if (!m) throw new Error(`No message ${a.message_id} among the last 50.`);
    const images = await api.pictures(chatOf(ctx), m);
    return images.length ? { text: `${images.length} picture(s) of the message.`, images } : "This message holds no picture.";
  },
});

const MAX_IMAGES = 16;
export const readAttachment = tool({
  name: "read_attachment",
  description:
    "Read the files and pictures sent in a message of the chat (by its id), all of them or the one named: a picture is shown as it is, a GIF as a few frames, an Excel workbook (.xlsx, .csv) as its sheets' cells (sheet, rows and from choose what to read: a long sheet is read by parts; to compute on the whole file: import_message_file, then query_files), a Power BI file (.pbix) as its pages, visuals and fields, a PowerPoint (.pptx) as its slides' texts and pictures (slides chooses which). Pictures pasted in the message itself are included.",
  args: z.object({ message_id: z.string(), filename: z.string().optional(), sheet: z.string().optional(), rows: z.number().int().min(1).max(500).optional(), from: z.number().int().min(1).optional().describe("First row to show (default 1): read a big sheet by parts, 500 rows at most per call."), slides: z.array(z.number().int().min(1)).max(10).optional() }),
  async run(a, ctx) {
    const api = teamsApi();
    const chatId = chatOf(ctx);
    const m = (await api.messages(chatId, 50)).find((x) => x.id === a.message_id && !x.deletedDateTime);
    if (!m) throw new Error(`No message ${a.message_id} among the last 50.`);
    const named = (m.attachments ?? []).filter((x) => x.name && x.contentUrl && (!a.filename || x.name === a.filename));
    if (a.filename && !named.length) throw new Error(`No attachment "${a.filename}" in this message: ${(m.attachments ?? []).map((x) => x.name).filter(Boolean).join(", ") || "none"}.`);
    if (named.length && !api.attachment) throw new Error("Attachments cannot be read here.");
    const out: ReadOutput[] = [];
    for (const f of named) {
      try {
        const file = await api.attachment!(chatId, m.id, f.name);
        out.push(await readFile(file, a));
      } catch (e) {
        out.push({ text: `"${f.name}" could not be read: ${e instanceof Error ? e.message : e}${kindOf(f.name) ? "" : " (not a picture, Excel, Power BI or PowerPoint file)"}` });
      }
    }
    // Pictures pasted in the message (not files): only when no file was named.
    if (!a.filename) {
      const pasted = await api.pictures(chatId, m);
      if (pasted.length) out.push({ text: `${pasted.length} picture(s) pasted in the message.`, images: pasted });
    }
    if (!out.length) return "This message holds no file or picture.";
    return { text: out.map((o) => o.text).join("\n\n"), images: out.flatMap((o) => o.images ?? []).slice(0, MAX_IMAGES) };
  },
});

export const sendReportPicture = tool({
  name: "send_report_picture",
  description: "Take a picture of a page (or one visual) of a report and send it with your answer; a report folder's .pbix goes with it. Use it for a table, a chart or any other visual, once it is built (the picture waits for the last change to be written).",
  args: z.object({ ...which, page: z.string().optional(), visual: z.string().optional(), filters: z.array(viewFilter).optional() }),
  async run(a, ctx) {
    const { r, shot } = await reportPicture(ctx, a);
    // A visual answered as a picture comes with the report's file (the .pbix of the report built for it).
    if (a.report && r.kind === "pbix" && documentKind(inProject(ctx.project, a.report), true) === "builder") ctx.effect("attachment", { projectId: ctx.project.id, path: inProject(ctx.project, a.report) });
    ctx.effect("image", { name: `${shot.page.displayName.replace(/[\\/:*?"<>|]/g, "_")}.png`, mediaType: "image/png", data: base64(shot.png) });
    return { text: `The picture of page "${shot.page.displayName}" is sent with your answer. Visuals: ${shot.visuals.map((v) => `${v.type} "${v.title ?? ""}"`).join(", ")}.${shot.notDrawn.length ? ` NOT DRAWN: ${shot.notDrawn.map((v) => `${v.type} "${v.title ?? ""}"`).join(", ")}: fix them and take it again.` : ""}`, images: [{ mediaType: "image/png", data: base64(shot.png) }] };
  },
});

export const sendGif = tool({
  name: "send_gif",
  description: `Send a GIF of the mascot with your answer. You choose its expression (${EXPRESSIONS.join(", ")}) and its outfit (${Object.entries(OUTFIT_NAMES).map(([k, v]) => `${k}: ${v}`).join("; ")}) to fit the moment: e.g. party for a celebration, santa around Christmas, data scientist for a data joke, sad for bad news. For a remark outside your job (a compliment, a teasing, an insult: answer with humour, in character), or at the end of an exchange when the person says they have their answer.`,
  args: z.object({ mood: z.enum(EXPRESSIONS), outfit: z.enum(OUTFITS).optional() }),
  async run(a, ctx) {
    ctx.effect("gif", gifKey(a.outfit ?? "diver", a.mood));
    return `The ${a.mood} GIF (${a.outfit ?? "diver"}) goes with your answer.`;
  },
});

export const TEAMS_TOOLS = [readChat, lookAtMessage, readAttachment, sendGif];
