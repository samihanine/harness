/**
 * The Assistant server (Bun): serves the app and its API. The state is one SQLite database (server/db); the AI is
 * called from here with the screen's tools; Microsoft (Power BI, Fabric, Graph) is called from here with each user's
 * sign-in, which never reaches the browser (except the Power BI token the embeds need).
 *
 *   bun server/main.ts            API on PORT (default 3301; `bun dev` puts Vite in front on 3300)
 *   bun run build && bun server/main.ts --prod   the built app and the API on one port
 *
 * It listens on 127.0.0.1 and refuses requests from another site (CSRF, DNS rebinding). HOST and
 * HUB_ALLOWED_HOSTS open it to a network: each browser session signs in with its own Microsoft account.
 */
import type { ChatEvent, ChatRequest, SettingsPatch } from "@shared/types";
import { authStatus, embedToken, signIn, signOut } from "./ms/auth";
import { browserResult, forgetConversation, runChat } from "./agent/run";
import { cleanFiles, fileInfo, readStoredFile, saveFile } from "./files";
import { publicSettings, resetSettings, settings, updateSettings } from "./settings";
import { modelsOf, providerFor } from "./llm";
import { AuthError } from "./llm/types";
import { createTeams, deleteTeams, listTeams, removeTeamsChat, resetTeamsLimit, setTeamsChat, startTeams, teamsHistory, teamsMessages, teamsStatus, updateTeams, type TeamsConfig } from "./teams/bot";
import { deckPdf, deckPptx, powerbiPicture } from "./slides/render";
import { zonesWithErrors } from "./slides/zones";
import { layoutMedia, layoutTemplate, presentationDeck } from "./presenter/deck";
import { parseLink } from "@shared/links";
import { resolveReport } from "./pbi/resolve";
import { datasetCatalog, reportCatalog } from "./pbi/catalog";
import { closeBrowser, warmReport } from "./capture/browser";
import { hasApp, staticFile } from "./static";
import { withSession } from "./session";
import { asUser, currentUserId, row, rows, run } from "./db";
import { deleteRow, exportAll, exportTable, insertRow, readTable, updateRow, writeSlidesText } from "./routes/db";
import { TABLES } from "./db/sql";
import { addDataset, refreshDataset } from "./library/datasets";
import { addReport, readReport } from "./library/reports";
import { addResource, refreshResource } from "./library/resources";
import { toMarkdown } from "./library/markdown";
import { testConfluence } from "./library/confluence";
import { convertOldReports, folderFiles, folderReport, folderReportPbix, insertFolderReport, newReportFiles, previewErrors, previewing, previewReport, pulledFiles, serverReportFromPbix, writeFolder } from "./folders/report";
import { serverStore, type FileContent } from "./folders/store";
import { isLegacy, legacyToPbir } from "./pbi/legacy";
import { partsOf } from "./folders/store";
import { datasetRow } from "./library/datasets";
import { analysisXlsx } from "./analysis/xlsx";
import { tableData } from "./analysis/compute";
import { importFile } from "./analysis/sources";
// The elements' hooks (files and Power BI follow their rows).
import "./elements/presentation";
import "./elements/analysis";
import "./elements/library";
import "./elements/workbook";
import { createWorkbook, loadBook, sheetView, workbookFile } from "./workbook/engine";
import { readFile } from "node:fs/promises";
import "./trainer/view";

/** Production: the built app is served too (always in the executable, which embeds it). */
const PROD = process.argv.includes("--prod") || process.env.NODE_ENV === "production" || (!process.argv[1]?.endsWith(".ts") && hasApp());
const PORT = Number(process.env.PORT ?? (PROD ? 3300 : 3301));
const HOST = process.env.HOST ?? "127.0.0.1";

/** Hosts the API answers (the page's own address); others are refused. */
const allowed = new Set([`127.0.0.1:${PORT}`, `localhost:${PORT}`, "127.0.0.1:3300", "localhost:3300", ...(process.env.HUB_ALLOWED_HOSTS ?? "").split(",").map((h) => h.trim()).filter(Boolean)]);
function sameOrigin(req: Request) {
  const host = req.headers.get("host");
  if (!host || !allowed.has(host)) return false;
  const origin = req.headers.get("origin");
  return !origin || allowed.has(origin.replace(/^https?:\/\//, ""));
}

const json = (body: unknown, status = 200) => Response.json(body, { status, headers: { "Cache-Control": "no-store" } });
const fail = (e: unknown, status = 500) => json({ error: e instanceof Error ? e.message : String(e) }, status);
const ref = (u: URL) => ({ id: u.searchParams.get("id") ?? "", groupId: u.searchParams.get("groupId") || undefined, appId: u.searchParams.get("appId") || undefined });
const GUID = /^[0-9a-f-]{36}$/i;

function chat(req: Request, userId: number) {
  return req.json().then((body: ChatRequest) => {
    const abort = new AbortController();
    req.signal.addEventListener("abort", () => abort.abort());
    const enc = new TextEncoder();
    const stream = new ReadableStream({
      async start(controller) {
        let closed = false;
        const emit = (e: ChatEvent) => {
          if (!closed) controller.enqueue(enc.encode(`data: ${JSON.stringify(e)}\n\n`));
        };
        // A comment every 15 s keeps proxies from closing a long silent turn.
        const ping = setInterval(() => !closed && controller.enqueue(enc.encode(": ping\n\n")), 15_000);
        try {
          await asUser(userId, () => runChat(body, emit, abort.signal));
        } catch (e) {
          emit({ type: "error", error: e instanceof Error ? e.message : String(e) });
        } finally {
          closed = true;
          clearInterval(ping);
          try {
            controller.close();
          } catch {}
        }
      },
      cancel() {
        abort.abort();
      },
    });
    return new Response(stream, { headers: { "Content-Type": "text/event-stream", "Cache-Control": "no-cache", "X-Accel-Buffering": "no" } });
  });
}

const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
const download = (data: Uint8Array, type: string, name: string) =>
  new Response(data as unknown as BodyInit, { headers: { "Content-Type": type, "Content-Disposition": `attachment; filename*=UTF-8''${encodeURIComponent(name)}`, "Cache-Control": "no-store" } });
const nameOf = (table: string, id: number) => row<{ name: string }>(`SELECT name FROM ${table} WHERE id = ? AND (public = 1 OR owner_id = ?)`, id, currentUserId())?.name ?? (() => { throw Object.assign(new Error(`No ${table} ${id}`), { status: 404 }); })();
const titleOf = (table: string, id: number) => row<{ title: string }>(`SELECT title FROM ${table} WHERE id = ? AND owner_id = ?`, id, currentUserId())?.title ?? (() => { throw Object.assign(new Error(`No ${table} ${id}`), { status: 404 }); })();
const safe = (s: string) => s.replace(/[\\/:*?"<>|]+/g, " ").trim() || "file";

async function api(req: Request, url: URL, sessionId: string): Promise<Response> {
  const p = url.pathname;
  const m = req.method;
  // Auth (Microsoft): each browser session signs in with its account.
  if (p === "/api/auth" && m === "GET") return json(await authStatus(sessionId));
  if (p === "/api/auth/sign-in" && m === "POST") return json(await signIn(sessionId));
  if (p === "/api/auth/sign-out" && m === "POST") return (signOut(sessionId), json({ ok: true }));
  // Settings (the server's, shared by its users)
  if (p === "/api/settings" && m === "GET") return json({ ...(await publicSettings()), models: modelsOf((await settings()).ai.provider) });
  if (p === "/api/settings/reset" && m === "POST") {
    const s = await resetSettings(((await req.json()) as { part: "general" | "ai" | "powerbi" | "confluence" }).part);
    return json({ ...s, models: modelsOf((await settings()).ai.provider) });
  }
  if (p === "/api/settings/test-ai" && m === "POST") {
    const s = await settings();
    const t = Date.now();
    if (s.ai.provider === "claude-code") {
      const { runClaudeCode } = await import("./llm/claude-code");
      let text = "";
      await runClaudeCode({ conv: { system: "Answer with one word." }, tools: [], runTool: async () => ({ output: "", isError: false }), emit: (e) => e.type === "text" && (text += e.text), signal: AbortSignal.timeout(90_000), model: s.ai.model, effort: "low", maxSteps: 1, config: s.ai.claudeCode, user: { role: "user", content: [{ type: "text", text: "Say OK." }] } });
      return json({ ok: true, text: `Claude Code answered "${text.trim().slice(0, 40)}" with ${s.ai.model} (${Date.now() - t} ms).` });
    }
    const r = await providerFor(s, () => "connection-test").complete({ system: "Answer with one word.", messages: [{ role: "user", content: [{ type: "text", text: "Say OK." }] }], tools: [], model: s.ai.model, effort: "low", signal: AbortSignal.timeout(60_000) });
    const text = r.message.content.filter((b) => b.type === "text").map((b) => (b as { text: string }).text).join("");
    return json({ ok: true, text: `${s.ai.provider} answered "${text.trim().slice(0, 40)}" with ${s.ai.model} (${Date.now() - t} ms).` });
  }
  if (p === "/api/settings/test-confluence" && m === "POST") return json({ ok: true, text: await testConfluence() });
  if (p === "/api/settings" && m === "PUT") {
    const s = await updateSettings((await req.json()) as SettingsPatch);
    return json({ ...s, models: modelsOf((await settings()).ai.provider) });
  }
  // MAIA web as an OpenAI-style API (tools, images, files): server/llm/maia-web.ts
  if (p === "/api/maia-web/v1/chat/completions" && m === "POST") {
    const { maiaWebCredentials } = await import("./settings");
    const { chatCompletions } = await import("./llm/maia-web");
    const creds = maiaWebCredentials(await settings());
    if (!creds) return json({ error: { message: "No MAIA web tokens: paste them in Settings › AI." } }, 401);
    try {
      return json(await chatCompletions(creds, await req.json(), { signal: req.signal }));
    } catch (e) {
      return json({ error: { message: e instanceof Error ? e.message : String(e) } }, e instanceof AuthError ? 401 : 502);
    }
  }
  // Everything below is the signed-in user's.
  const userId = currentUserId();
  if (p === "/api/embed-token" && m === "GET") return json(await embedToken());
  // Chat
  if (p === "/api/chat" && m === "POST") return chat(req, userId);
  if (p === "/api/chat/tool-result" && m === "POST") {
    const b = (await req.json()) as { callId: string; result?: unknown; error?: string };
    return json({ ok: browserResult(b.callId, b.result, b.error) });
  }
  if (p.startsWith("/api/chat/") && m === "DELETE") return json({ ok: forgetConversation(p.split("/")[3]) });
  // Conversations: the history of each screen, their messages (the answers kept in the database), rating, comment.
  if (p === "/api/conversations" && m === "GET") {
    const screen = url.searchParams.get("screen");
    return json(rows(`SELECT id, screen, item_kind, item_id, title, rating, comment, inspirations, resources, created_at, updated_at FROM conversation WHERE owner_id = ?${screen ? " AND screen = ?" : ""} ORDER BY updated_at DESC LIMIT 500`, userId, ...(screen ? [screen] : [])));
  }
  const conv = p.match(/^\/api\/conversations\/([\w-]+)$/);
  if (conv) {
    const c = row<Record<string, unknown>>("SELECT * FROM conversation WHERE id = ? AND owner_id = ?", conv[1], userId);
    if (!c) return fail("No such conversation", 404);
    if (m === "GET") {
      const items = rows<{ role: string; text: string; data: string | null }>("SELECT role, text, data FROM message WHERE conversation_id = ? ORDER BY position", conv[1]);
      return json({ ...c, items: items.map((i) => (i.data ? JSON.parse(i.data) : { kind: i.role, text: i.text })) });
    }
    if (m === "PATCH") {
      const b = (await req.json()) as { title?: string; rating?: string | null; comment?: string | null; view?: string | null; tabs?: string | null };
      for (const k of ["title", "rating", "comment", "view", "tabs"] as const) if (k in b) run(`UPDATE conversation SET ${k} = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?`, b[k] ?? null, conv[1]);
      return json({ ok: true });
    }
    if (m === "DELETE") return (run("DELETE FROM conversation WHERE id = ?", conv[1]), forgetConversation(conv[1]), json({ ok: true }));
  }
  // Files
  if (p === "/api/files" && m === "POST") {
    const form = await req.formData();
    const file = form.get("file");
    if (!(file instanceof Blob)) return fail("No file", 400);
    if (file.size > 100 * 1024 * 1024) return fail("File larger than 100 MB", 413);
    const id = String(form.get("id") ?? "") || undefined;
    return json(await saveFile(new Uint8Array(await file.arrayBuffer()), (file as File).name ?? "file", file.type, id));
  }
  // A file of the app as markdown (the general chat's viewer: Word, PowerPoint, Excel, PDF…).
  const asMarkdown = p.match(/^\/api\/files\/([\w-]+)\/markdown$/);
  if (asMarkdown && m === "GET") {
    const { ref, data } = await readStoredFile(asMarkdown[1]);
    return new Response(await toMarkdown(ref.name, data), { headers: { "Content-Type": "text/markdown; charset=utf-8", "Cache-Control": "private, max-age=3600" } });
  }
  if (p.startsWith("/api/files/")) {
    const id = p.split("/")[3];
    if (m === "HEAD") return new Response(null, { status: (await fileInfo(id)) ? 200 : 404 });
    const { ref: f, data } = await readStoredFile(id);
    const inline = f.type.startsWith("image/") || url.searchParams.has("inline");
    return new Response(data as unknown as BodyInit, { headers: { "Content-Type": f.type, "Content-Disposition": `${inline ? "inline" : "attachment"}; filename*=UTF-8''${encodeURIComponent(f.name)}`, "Cache-Control": "private, max-age=86400" } });
  }
  // Excel screen: a workbook uploaded (or empty), its file, its sheets as the screen draws them.
  if (p === "/api/workbooks" && m === "POST") {
    if ((req.headers.get("content-type") ?? "").includes("multipart/form-data")) {
      const file = (await req.formData()).get("file");
      if (!(file instanceof Blob)) return fail("No file", 400);
      if (file.size > 50 * 1024 * 1024) return fail("Workbook larger than 50 MB", 413);
      const name = (file as File).name ?? "Workbook";
      if (!/\.(xlsx|xlsm)$/i.test(name)) return fail("An Excel workbook (.xlsx, .xlsm) is expected.", 400);
      return json({ id: await createWorkbook(name, userId, new Uint8Array(await file.arrayBuffer())) });
    }
    const b = (await req.json()) as { name?: string };
    return json({ id: await createWorkbook(b.name?.trim() || "New workbook", userId) });
  }
  const book = p.match(/^\/api\/workbooks\/(\d+)\/(file|view)$/);
  if (book && m === "GET") {
    const id = Number(book[1]);
    const w = row<{ name: string; owner_id: number }>("SELECT name, owner_id FROM workbook WHERE id = ?", id);
    if (!w || w.owner_id !== userId) return fail("No such workbook", 404);
    if (book[2] === "file") return download(new Uint8Array(await readFile(workbookFile(id))), XLSX, `${safe(w.name)}.xlsx`);
    return json(sheetView(await loadBook(id), url.searchParams.get("sheet") ?? undefined));
  }
  // The database: the Library's grid (each table as the user may see it), edited as the AI does (server/routes/db.ts).
  if (p === "/api/library/export" && m === "GET") return new Response(JSON.stringify(exportAll(), null, 2), { headers: { "Content-Type": "application/json", "Content-Disposition": `attachment; filename="assistant-export.json"` } });
  if (p === "/api/db" && m === "GET") return json(Object.keys(TABLES).filter((t) => t !== "user"));
  const exported = p.match(/^\/api\/db\/(\w+)\/export\.(json|csv)$/);
  if (exported && m === "GET") {
    const f = exportTable(exported[1], exported[2] as "json" | "csv");
    return new Response(f.body, { headers: { "Content-Type": f.type, "Content-Disposition": `attachment; filename="${exported[1]}.${exported[2]}"` } });
  }
  const grid = p.match(/^\/api\/db\/(\w+)(?:\/(\d+))?$/);
  if (grid) {
    const [, table, id] = grid;
    if (m === "GET" && !id) {
      const where: Record<string, string> = {};
      for (const [k, v] of url.searchParams) if (!["search", "limit", "offset"].includes(k)) where[k] = v;
      return json(await readTable(table, { where, search: url.searchParams.get("search") ?? undefined, limit: Number(url.searchParams.get("limit")) || undefined, offset: Number(url.searchParams.get("offset")) || undefined }));
    }
    if (m === "POST" && !id) return json(await insertRow(table, (await req.json()) as Record<string, unknown>));
    if (m === "PATCH" && id) return json(await updateRow(table, id, (await req.json()) as Record<string, unknown>));
    if (m === "DELETE" && id) return json(await deleteRow(table, id));
  }
  // The library: semantic models, reports and documents added by their link, read again on demand.
  if (p === "/api/library/datasets" && m === "POST") {
    const b = (await req.json()) as { link: string; description?: string; public?: boolean };
    return json({ id: await addDataset(b.link, b) });
  }
  if (p === "/api/library/reports" && m === "POST") {
    const b = (await req.json()) as { link: string; description?: string; public?: boolean };
    return json({ id: await addReport(b.link, b) });
  }
  if (p === "/api/library/resources" && m === "POST") {
    const b = (await req.json()) as { url: string; description?: string; public?: boolean };
    return json({ ids: await addResource(b.url, b) });
  }
  // A document's markdown as the assistant reads it (one .md file).
  const md = p.match(/^\/api\/library\/resources\/(\d+)\/markdown$/);
  if (md && m === "GET") {
    const r = row<{ name: string; markdown: string | null }>("SELECT name, markdown FROM resource WHERE id = ? AND (public = 1 OR owner_id = ?)", Number(md[1]), userId);
    if (!r) return json({ error: "No such document." }, 404);
    if (url.searchParams.has("inline")) return new Response(r.markdown ?? "", { headers: { "Content-Type": "text/markdown; charset=utf-8", "Cache-Control": "no-store" } });
    return download(new TextEncoder().encode(r.markdown ?? ""), "text/markdown; charset=utf-8", `${r.name.replace(/\.[a-z0-9]{2,5}$/i, "").replace(/[\\/:*?"<>|]+/g, " ").trim() || "document"}.md`);
  }
  const refresh = p.match(/^\/api\/library\/(dataset|report|resource)s\/(\d+)\/refresh$/);
  if (refresh && m === "POST") {
    const id = Number(refresh[2]);
    if (refresh[1] === "dataset") await refreshDataset(id);
    else if (refresh[1] === "report") await readReport(id);
    else await refreshResource(id, true);
    return json({ ok: true });
  }
  // Power BI
  if (p === "/api/powerbi/reports") return json(await reportCatalog());
  if (p === "/api/powerbi/datasets") return json(await datasetCatalog());
  if (p === "/api/powerbi/report") {
    const r = ref(url);
    if (!GUID.test(r.id)) return fail("Bad report id", 400);
    return json(await resolveReport(r));
  }
  if (p === "/api/powerbi/test") {
    const t = Date.now();
    const [reports, models] = await Promise.all([reportCatalog(), datasetCatalog()]);
    return json({ ok: true, text: `${reports.length} reports and ${models.length} semantic models reachable (${Date.now() - t} ms).` });
  }
  if (p === "/api/powerbi/warm" && m === "POST") {
    // The report on screen opened in the headless browser ahead of time (the first picture is then quick).
    const b = (await req.json()) as { id: string; groupId?: string; appId?: string };
    if (GUID.test(b.id)) warmReport(b);
    return json({ ok: true });
  }
  if (p === "/api/dax" && m === "POST") {
    // The DAX console: a query on a library model (the app's limits apply).
    const b = (await req.json()) as { datasetId: number; query: string };
    const d = row<{ pbi_id: string; workspace_id: string | null }>("SELECT pbi_id, workspace_id FROM dataset WHERE id = ? AND (public = 1 OR owner_id = ?)", b.datasetId, userId);
    if (!d) return fail("No such semantic model", 404);
    const { dax } = await import("./pbi/dax");
    return json([...(await dax({ id: d.pbi_id, groupId: d.workspace_id ?? undefined }, b.query))]);
  }
  // Builder: a report is a folder of PBIR files — on the user's computer (the screen holds the access and sends its
  // files), or on the server (made by an assistant). Its preview is a copy in My workspace made from the files.
  if (p === "/api/builder/new" && m === "POST") {
    // A new report's files (a blank page live-connected to the model), written by the screen into the folder chosen.
    const b = (await req.json()) as { name: string; datasetId: number };
    const d = datasetRow(b.datasetId);
    if (!d || !(d.public || d.owner_id === userId)) return fail("No such semantic model", 404);
    return json(await newReportFiles(b.name, d));
  }
  if (p === "/api/builder/folders" && m === "POST") {
    // A folder of the user's computer opened (or just made) as a report.
    const b = (await req.json()) as { name: string; folder: string; datasetId?: number | null };
    return json({ id: insertFolderReport(b.name.replace(/\.Report$/i, "") || "Report", { folder: b.folder, place: "browser", datasetId: b.datasetId ?? null }) });
  }
  if (p === "/api/builder/pbix" && m === "POST") {
    // A .pbix dropped: its report becomes a folder on the server (to look at, or to save on the computer).
    const b = (await req.json()) as { fileId: string; name: string };
    return json({ id: await serverReportFromPbix(new Uint8Array((await readStoredFile(b.fileId)).data), b.name.replace(/\.pbix$/i, "")) });
  }
  if (p === "/api/builder/convert" && m === "POST") {
    // The old format (one report.json) as PBIR files: what the assistant works on.
    const b = (await req.json()) as { files: FileContent[] };
    const parts = partsOf(b.files);
    if (!isLegacy(parts)) return fail("The folder is already in the PBIR format", 400);
    const files = legacyToPbir(parts).parts.filter((x) => x.path.startsWith("definition/")).map((x) => ({ path: x.path, text: Buffer.from(x.payload, "base64").toString("utf8") }));
    return json({ files, removed: ["report.json"] });
  }
  const bld = p.match(/^\/api\/builder\/reports\/(\d+)\/(preview|status|pull|pbix|files|folder|model)$/);
  if (bld) {
    const r = folderReport(Number(bld[1]));
    if (!r || r.kind !== "pbix" || r.owner_id !== userId) return fail("No such Builder report", 404);
    const what = bld[2];
    const sent = m === "POST" ? ((await req.json().catch(() => ({}))) as { files?: FileContent[]; folder?: string; datasetId?: number | null }) : {};
    // The folder's files: sent by the screen (the user's folder), else read on the server.
    const files = async () => sent.files ?? (r.folder_place === "server" ? await folderFiles(r) : []);
    if (what === "status") return json({ previewing: previewing(r.id), error: previewErrors.get(r.id) });
    if (what === "preview" && m === "POST") return json(await previewReport(r.id, await files()));
    if (what === "pbix" && (m === "POST" || m === "GET")) return download(await folderReportPbix(r.id, await files()), "application/octet-stream", `${safe(r.name)}.pbix`);
    if (what === "files" && m === "GET") {
      if (r.folder_place !== "server") return fail("The report's folder is on the user's computer", 400);
      return json(await folderFiles(r));
    }
    if (what === "pull" && m === "POST") {
      // A save in Power BI's editor: the folder follows (the screen writes the files to the user's folder).
      const current = await files();
      const out = await pulledFiles(r.id, current);
      if (r.folder_place === "server") await writeFolder(r, serverStore(r.folder!), out.files, out.removed);
      return json(out);
    }
    if (what === "folder" && m === "POST") {
      // The report saved in a folder of the user's computer (it was on the server): the screen holds it from now on.
      run("UPDATE report SET folder = ?, folder_place = 'browser' WHERE id = ?", sent.folder ?? r.name, r.id);
      return json({ ok: true });
    }
    if (what === "model" && m === "POST") {
      run("UPDATE report SET dataset_id = ? WHERE id = ?", sent.datasetId ?? null, r.id);
      return json({ ok: true });
    }
  }
  // Data Scientist: the analysis's tables computed (DAX or SQL), a file's sheet imported, the workbook with CUBE formulas.
  const ana = p.match(/^\/api\/analyses\/(\d+)\/(import|xlsx)$/);
  if (ana) {
    const id = Number(ana[1]);
    const name = titleOf("analysis", id);
    if (ana[2] === "import" && m === "POST") {
      const b = (await req.json()) as { fileId: string; sheet?: string };
      return json(await importFile(id, b.fileId, b.sheet));
    }
    if (ana[2] === "xlsx" && m === "GET") return download(await analysisXlsx(id), XLSX, `${safe(name)}.xlsx`);
  }
  const tab = p.match(/^\/api\/analysis-tables\/(\d+)\/data$/);
  if (tab && m === "GET") return json(await tableData(Number(tab[1]), url.searchParams.has("fresh")));
  // Presenter: a presentation's rows as markdown × templates, drawn as the app draws them (PDF) or as a native PowerPoint.
  const text = p.match(/^\/api\/presentations\/(\d+)\/text$/);
  if (text && m === "PUT") return json(await writeSlidesText(Number(text[1]), String(((await req.json()) as { text: string }).text ?? "")));
  const pres = p.match(/^\/api\/presentations\/(\d+)\/(deck|pptx|pdf)$/);
  if (pres && m === "GET") {
    const id = Number(pres[1]);
    const name = titleOf("presentation", id);
    const deck = presentationDeck(id, { withHidden: pres[2] === "deck" });
    if (pres[2] === "deck") return json(deck);
    if (pres[2] === "pptx") return download(await deckPptx(deck.markdown, deck.templates, name), PPTX, `${safe(name)}.pptx`);
    return download(await deckPdf(deck.markdown, deck.templates), "application/pdf", `${safe(name)}.pdf`);
  }
  if (p === "/api/layouts" && m === "GET") {
    // Every layout the user may use, as the engine draws them (`L<id>`, the keys of the decks), favorites first.
    const list = rows<{ id: number; key: string; public: number; presentation_id: number | null }>("SELECT id, key, public, presentation_id FROM layout WHERE public = 1 OR owner_id = ? ORDER BY favorite DESC, name", userId);
    return json(list.map((l) => { const t = layoutTemplate(l.id); return t && { ...t, id: `L${l.id}`, rowId: l.id, key: l.key, public: !!l.public, presentationId: l.presentation_id }; }).filter(Boolean));
  }
  if (p.startsWith("/api/assets/template/") && m === "GET") {
    const f = staticFile(`assets/template/${p.split("/").pop()!.replace(/[^\w.-]/g, "")}`);
    return f ? new Response(f, { headers: { "Cache-Control": "max-age=86400" } }) : fail("No such picture", 404);
  }
  if (p.startsWith("/api/layouts/media/") && m === "GET") {
    const f = layoutMedia(decodeURIComponent(p.split("/").pop()!));
    return f ? new Response(f, { headers: { "Cache-Control": "no-cache" } }) : fail("No such picture", 404);
  }
  if (p === "/api/slides/zones" && m === "POST") {
    // The sizes of pages and the places of visuals, and why those that cannot be read could not.
    const b = (await req.json()) as { keys: string[]; since?: number };
    return json(await zonesWithErrors(b.keys, Number(b.since) || 0));
  }
  if (p === "/api/slides/powerbi" && m === "GET") {
    // A slide's Power BI view: a whole page (pictured once for all its slides), a part of it, a visual. `since`: not older.
    const r = (url.searchParams.get("region") ?? "").split(",").map(Number);
    const png = await powerbiPicture(url.searchParams.get("url") ?? "", r.length === 4 && r.every(Number.isFinite) ? { x: r[0], y: r[1], w: r[2], h: r[3] } : undefined, Number(url.searchParams.get("since")) || 0);
    return new Response(png as unknown as BodyInit, { headers: { "Content-Type": "image/png", "Cache-Control": "private, max-age=3600" } });
  }
  if (p === "/api/slides/resolve" && m === "POST") {
    // Power BI links of slides → the report's ids, page and visual names, for live views in the presentation.
    const { urls } = (await req.json()) as { urls: string[] };
    return json(await Promise.all(urls.map(async (u) => {
      const l = parseLink(u);
      const id = l?.report ?? l?.bare;
      if (!id) return { url: u, error: "Not a report link" };
      try {
        const r = await resolveReport({ id, groupId: l?.groupId, appId: l?.appId });
        return { url: u, ref: { id: r.id, groupId: r.groupId, appId: r.appId }, pageName: l?.page ? decodeURIComponent(l.page) : undefined, visualName: l?.visual };
      } catch (e) {
        return { url: u, error: e instanceof Error ? e.message : String(e) };
      }
    })));
  }
  // Teams: the user's assistants, each watching chats (its settings are its messenger row).
  const messengerId = url.searchParams.get("id") ?? "";
  if (p === "/api/teams/list" && m === "GET") return json(await listTeams(userId));
  if (p === "/api/teams/create" && m === "POST") return json(await createTeams(userId));
  if (p === "/api/teams/delete" && m === "POST") return json((await deleteTeams(((await req.json()) as { id: string }).id, userId), { ok: true }));
  if (p === "/api/teams" && m === "GET") return json(await teamsStatus(messengerId, userId));
  if (p === "/api/teams" && m === "POST") return json(await updateTeams((await req.json()) as Partial<TeamsConfig>, messengerId, userId));
  if (p === "/api/teams/reset-limit" && m === "POST") return json(await resetTeamsLimit(messengerId, userId));
  if (p === "/api/teams/history" && m === "GET") return json(await teamsHistory(messengerId, userId));
  if (p === "/api/teams/messages" && m === "GET") return json(await teamsMessages(messengerId, userId, url.searchParams.get("chat") ?? undefined));
  if (p === "/api/teams/chat" && m === "POST") return json(await setTeamsChat(((await req.json()) as { link: string }).link, messengerId, userId));
  if (p === "/api/teams/chat/remove" && m === "POST") return json(await removeTeamsChat(((await req.json()) as { chat: string }).chat, messengerId, userId));

  return fail(`No route ${m} ${p}`, 404);
}

async function serveStatic(url: URL) {
  const path = decodeURIComponent(url.pathname).replace(/\.\.+/g, "").replace(/^\/+/, "");
  const file = path ? staticFile(`dist/${path}`) : undefined;
  if (file) return new Response(file, path.startsWith("assets/") ? { headers: { "Cache-Control": "public, max-age=31536000, immutable" } } : undefined);
  return new Response(staticFile("dist/index.html"), { headers: { "Content-Type": "text/html" } });
}

const server = Bun.serve({
  hostname: HOST,
  port: PORT,
  idleTimeout: 255,
  async fetch(req) {
    const url = new URL(req.url);
    if (url.pathname.startsWith("/api/")) {
      if (!sameOrigin(req)) return new Response("forbidden", { status: 403 });
      try {
        return await withSession(req, (session) => api(req, url, session.id));
      } catch (e) {
        const status = (e as { status?: number }).status;
        return fail(e, e instanceof Error && /Not signed in/.test(e.message) ? 401 : status && status >= 400 && status < 600 ? status : 500);
      }
    }
    if (PROD && hasApp()) return serveStatic(url);
    return new Response("Assistant API. The app: bun dev → http://localhost:3300", { status: 404 });
  },
});

void cleanFiles();
void convertOldReports();
startTeams();
setInterval(() => void cleanFiles(), 86_400_000).unref?.();
for (const sig of ["SIGINT", "SIGTERM"] as const)
  process.on(sig, async () => {
    await closeBrowser();
    process.exit(0);
  });
console.log(`Assistant server on http://${HOST}:${server.port}${PROD ? "" : " (API; the app runs on :3300 with bun dev)"}`);
