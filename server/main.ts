/**
 * The Assistant server (Bun): serves the app and its API. The state is one SQLite database (server/db); the AI is
 * called from here with the app's tools; Microsoft (Power BI, Fabric, Graph) is called from here with each user's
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
import { answerChat, chatPicture, createTeams, deleteTeams, linkedChat, linkedChats, listTeams, removeTeamsChat, resetTeamsLimit, setTeamsChat, startTeams, teamsHistory, teamsStatus, updateTeams, type TeamsConfig } from "./teams/bot";
import { liveTest } from "./slides/live-test";
import { powerbiPicture } from "./slides/render";
import { zonesWithErrors } from "./slides/zones";
import { layoutMedia, layoutTemplate } from "./presenter/deck";
import { parseLink } from "@shared/links";
import { resolveReport } from "./pbi/resolve";
import { datasetCatalog, reportCatalog } from "./pbi/catalog";
import { closeBrowser, warmReport } from "./capture/browser";
import { hasApp, staticFile } from "./static";
import { withSession } from "./session";
import { asUser, currentUserId, row, rows, run } from "./db";
import { deleteRow, exportAll, exportTable, insertRow, readTable, updateRow } from "./routes/db";
import { TABLES } from "./db/sql";
import { addDataset, refreshDataset } from "./library/datasets";
import { addReport, readReport } from "./library/reports";
import { addResource, refreshResource } from "./library/resources";
import { testConfluence } from "./library/confluence";
import { folderOfConversation, moveConversation, NEW_TITLE, projectRow, removeProject } from "./projects";
import { cleanVersions } from "./projects/versions";
import { projectPictureRoute, projectRoutes } from "./routes/projects";
// The elements' hooks (Power BI and the assistants follow their rows).
import { followSandboxes, sandboxApi } from "./sandbox/call";
import "./elements/library";
import "./elements/report";
import "./elements/layout";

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

const download = (data: Uint8Array, type: string, name: string) =>
  new Response(data as unknown as BodyInit, { headers: { "Content-Type": type, "Content-Disposition": `attachment; filename*=UTF-8''${encodeURIComponent(name)}`, "Cache-Control": "no-store" } });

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
      await runClaudeCode({ system: "Answer with one word.", tools: [], runTool: async () => ({ output: "", isError: false }), emit: (e) => e.type === "text" && (text += e.text), signal: AbortSignal.timeout(90_000), model: s.ai.model, effort: "low", maxSteps: 1, config: s.ai.claudeCode, user: { role: "user", content: [{ type: "text", text: "Say OK." }] } });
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
  // The projects, their folders and files (server/routes/projects.ts).
  if (p.startsWith("/api/projects")) {
    const r = await projectRoutes(req, url);
    if (r) return r;
  }
  if (p.startsWith("/api/project-pictures/") && m === "GET") return projectPictureRoute(url);
  // Conversations: the history (those with a message), their messages, project, tabs, rating, comment.
  if (p === "/api/conversations" && m === "GET") {
    const project = Number(url.searchParams.get("project")) || undefined;
    return json(rows(
      `SELECT c.id, c.title, c.pinned, c.rating, c.comment, c.created_at, c.updated_at, c.project_id, p.name AS project, p.kind AS project_kind FROM conversation c LEFT JOIN project p ON p.id = c.project_id
       WHERE c.owner_id = ? AND c.screen = 'chat' AND EXISTS (SELECT 1 FROM message m WHERE m.conversation_id = c.id)${project ? " AND c.project_id = ?" : ""} ORDER BY c.pinned DESC, c.updated_at DESC LIMIT 500`,
      userId, ...(project ? [project] : [])));
  }
  if (p === "/api/conversations" && m === "POST") {
    // A conversation opened before its first message (a file added or opened first): it has its folder at once.
    const b = (await req.json()) as { id: string; projectId?: number };
    if (!/^[\w-]{8,64}$/.test(b.id)) return fail("Bad conversation id", 400);
    if (b.projectId) projectRow(b.projectId);
    run("INSERT INTO conversation (id, owner_id, screen, project_id, title) VALUES (?, ?, 'chat', ?, ?) ON CONFLICT DO NOTHING", b.id, userId, b.projectId ?? null, NEW_TITLE);
    return json({ project_id: (await folderOfConversation(b.id)).id });
  }
  if (p === "/api/conversations/search" && m === "GET") {
    // Words of the titles and of the messages.
    const q = `%${(url.searchParams.get("q") ?? "").replace(/[%_\\]/g, "\\$&")}%`;
    return json(rows(
      `SELECT c.id, c.title, c.updated_at, p.name AS project, p.kind AS project_kind, (SELECT substr(m.text, max(1, instr(lower(m.text), lower(?1)) - 40), 160) FROM message m WHERE m.conversation_id = c.id AND m.text LIKE ?2 ESCAPE '\\' LIMIT 1) AS found
       FROM conversation c LEFT JOIN project p ON p.id = c.project_id WHERE c.owner_id = ?3 AND c.screen = 'chat' AND EXISTS (SELECT 1 FROM message m WHERE m.conversation_id = c.id)
       AND (c.title LIKE ?2 ESCAPE '\\' OR EXISTS (SELECT 1 FROM message m WHERE m.conversation_id = c.id AND m.text LIKE ?2 ESCAPE '\\')) ORDER BY c.updated_at DESC LIMIT 50`,
      url.searchParams.get("q") ?? "", q, userId));
  }
  const conv = p.match(/^\/api\/conversations\/([\w-]+)$/);
  if (conv) {
    const c = row<Record<string, unknown>>("SELECT c.id, c.screen, c.project_id, c.title, c.pinned, c.rating, c.comment, c.tabs, c.created_at, c.updated_at, p.name AS project, p.kind AS project_kind FROM conversation c LEFT JOIN project p ON p.id = c.project_id WHERE c.id = ? AND c.owner_id = ?", conv[1], userId);
    if (!c) return fail("No such conversation", 404);
    if (m === "GET") {
      const items = rows<{ role: string; text: string; data: string | null }>("SELECT role, text, data FROM message WHERE conversation_id = ? ORDER BY position", conv[1]);
      return json({ ...c, items: items.map((i) => (i.data ? JSON.parse(i.data) : { kind: i.role, text: i.text })) });
    }
    if (m === "PATCH") {
      const b = (await req.json()) as { title?: string; pinned?: boolean; rating?: string | null; comment?: string | null; tabs?: string | null; projectId?: number };
      if (b.projectId) {
        // Moved into a project: the files of its own folder come with it; the agent starts again from the messages.
        const moved = await moveConversation(conv[1], b.projectId);
        forgetConversation(conv[1]);
        return json({ ok: true, ...moved });
      }
      for (const k of ["title", "pinned", "rating", "comment", "tabs"] as const) if (k in b) run(`UPDATE conversation SET ${k} = ? WHERE id = ?`, k === "pinned" ? (b[k] ? 1 : 0) : (b[k] ?? null), conv[1]);
      return json({ ok: true });
    }
    if (m === "DELETE") {
      const own = c.project_kind === "scratch" ? Number(c.project_id) : undefined;
      forgetConversation(conv[1]);
      run("DELETE FROM conversation WHERE id = ?", conv[1]);
      // Its own folder goes to the app's trash with it.
      if (own) await removeProject(own);
      return json({ ok: true });
    }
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
  if (p.startsWith("/api/files/")) {
    const id = p.split("/")[3];
    if (m === "HEAD") return new Response(null, { status: (await fileInfo(id)) ? 200 : 404 });
    const { ref: f, data } = await readStoredFile(id);
    const inline = f.type.startsWith("image/") || url.searchParams.has("inline");
    return new Response(data as unknown as BodyInit, { headers: { "Content-Type": f.type, "Content-Disposition": `${inline ? "inline" : "attachment"}; filename*=UTF-8''${encodeURIComponent(f.name)}`, "Cache-Control": "private, max-age=86400" } });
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
  if (p === "/api/layouts" && m === "GET") {
    // Every layout the user may use, as the engine draws them (`L<id>`, the keys of the decks), favorites first.
    const list = rows<{ id: number; key: string; public: number }>("SELECT id, key, public FROM layout WHERE public = 1 OR owner_id = ? ORDER BY favorite DESC, name", userId);
    return json(list.map((l) => { const t = layoutTemplate(l.id); return t && { ...t, id: `L${l.id}`, rowId: l.id, key: l.key, public: !!l.public }; }).filter(Boolean));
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
  if (p === "/api/slides/live-test" && m === "GET") {
    // A PowerPoint that tells how this computer shows Power BI's add-in (Settings › Power BI).
    const id = Number(url.searchParams.get("report"));
    if (!row("SELECT 1 FROM report WHERE id = ? AND (public = 1 OR owner_id = ?)", id, userId)) return fail("No such report", 404);
    return new Response((await liveTest(id, Number(url.searchParams.get("page")) || undefined)) as unknown as BodyInit, { headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation", "Cache-Control": "no-store" } });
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
  if (p === "/api/teams/create" && m === "POST") return json(await createTeams(userId, ((await req.json()) as { projectId: number }).projectId));
  if (p === "/api/teams/delete" && m === "POST") return json((await deleteTeams(((await req.json()) as { id: string }).id, userId), { ok: true }));
  if (p === "/api/teams" && m === "GET") return json(await teamsStatus(messengerId, userId));
  if (p === "/api/teams" && m === "POST") return json(await updateTeams((await req.json()) as Partial<TeamsConfig>, messengerId, userId));
  if (p === "/api/teams/reset-limit" && m === "POST") return json(await resetTeamsLimit(messengerId, userId));
  if (p === "/api/teams/history" && m === "GET") return json(await teamsHistory(messengerId, userId));
  // The linked chats, shown as conversations of their project (read only; their answers turned on or off).
  if (p === "/api/teams/chats" && m === "GET") return json(await linkedChats(userId));
  const linked = p.match(/^\/api\/teams\/chats\/(\d+)(\/picture)?$/);
  if (linked && !linked[2] && m === "GET") return json(await linkedChat(Number(linked[1]), userId, url.searchParams.get("before") ?? undefined));
  if (linked && !linked[2] && m === "PATCH") return json(await answerChat(Number(linked[1]), userId, !!((await req.json()) as { enabled: boolean }).enabled));
  if (linked && linked[2] && m === "GET") {
    const r = await chatPicture(Number(linked[1]), userId, url.searchParams.get("message") ?? "", url.searchParams.get("content") ?? "");
    const type = r?.headers.get("content-type") ?? "";
    if (!r?.ok || !/^image\/(png|jpe?g|gif|webp|bmp)/i.test(type)) return fail("This picture cannot be read.", 404);
    return new Response(await r.arrayBuffer(), { headers: { "Content-Type": type, "Cache-Control": "private, max-age=86400", "X-Content-Type-Options": "nosniff" } });
  }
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
        if (url.pathname.startsWith("/api/sandbox/")) return await sandboxApi(req, url);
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
void cleanVersions();
startTeams();
followSandboxes();
setInterval(() => (void cleanFiles(), void cleanVersions()), 86_400_000).unref?.();
for (const sig of ["SIGINT", "SIGTERM"] as const)
  process.on(sig, async () => {
    await closeBrowser();
    process.exit(0);
  });
console.log(`Assistant server on http://${HOST}:${server.port}${PROD ? "" : " (API; the app runs on :3300 with bun dev)"}`);
