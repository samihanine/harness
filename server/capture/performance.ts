/**
 * How long a report page takes to open, as Power BI Desktop's Performance analyzer says it: the page opened in a browser
 * of its own (server/capture/browser.ts), each visual's time, and its queries as the page sends them — the wait, and the
 * part of it the model spent on DAX, which Power BI returns with the data.
 */
import type { Page, Request } from "playwright-core";
import type { Ref } from "@shared/types";
import { accessToken } from "../ms/auth";
import { embedUrl, reportPage, sharedBrowser } from "./browser";

export type QueryTime = { visual?: string; start: number; ms: number; dax?: number; bytes: number };
type Drawn = { t0: number; loaded: number; rendered: number; page: { name: string; displayName: string }; visuals: { name: string; type: string; title?: string; at?: number }[]; errors: string[] };
export type Opening = Omit<Drawn, "t0" | "visuals"> & { visuals: (Drawn["visuals"][number] & { queries: number; wait?: number; dax?: number })[]; queries: QueryTime[] };

const parsed = (v: unknown): any => {
  if (typeof v !== "string") return v;
  try {
    return JSON.parse(v);
  } catch {
    return undefined;
  }
};

/** The queries of one call of the page to the model, with the visual each is for and its time on the model. */
export function queriesOf(sent: unknown, received: unknown, start: number, ms: number, bytes: number): QueryTime[] {
  const queries = (parsed(sent)?.queries ?? []) as Record<string, any>[];
  const results = (parsed(received)?.results ?? []) as Record<string, any>[];
  return queries.map((q, i) => {
    const events = (results[i]?.result?.data?.metrics?.Events ?? []) as { Name?: string; Start?: string; End?: string }[];
    const dax = events.filter((e) => /DAX/i.test(e.Name ?? "") && e.Start && e.End).reduce((n, e) => n + Date.parse(e.End!) - Date.parse(e.Start!), 0);
    return { visual: parsed(q.ApplicationContext)?.Sources?.[0]?.VisualId, start, ms, bytes: Math.round(bytes / queries.length), ...(events.length ? { dax } : {}) };
  });
}

/** Embeds the report in the page and waits for all its visuals (60 s at most); times from the call, in milliseconds. */
export const drawReport = (page: Page, o: { id: string; url: string; token: string; pageName?: string; patience?: number }): Promise<Drawn> =>
  page.evaluate(
    ({ id, url, token, pageName, patience }) =>
      new Promise<any>((resolve, reject) => {
        const m = (window as any)["powerbi-client"].models;
        const t0 = Date.now();
        const since = () => Date.now() - t0;
        const drawn = new Map<string, number>();
        const errors = new Set<string>();
        let loaded = 0;
        let rendered = 0;
        let over = false;
        const report = (window as any).powerbi.embed(document.getElementById("r"), {
          type: "report", id, embedUrl: url, accessToken: token, tokenType: m.TokenType.Aad, permissions: m.Permissions.Read, viewMode: m.ViewMode.View, ...(pageName ? { pageName } : {}),
          settings: { visualRenderedEvents: true, panes: { filters: { visible: false }, pageNavigation: { visible: false } }, layoutType: m.LayoutType.Custom, customLayout: { displayOption: m.DisplayOption.FitToPage } },
        });
        const finish = async () => {
          if (over) return;
          over = true;
          try {
            const active = (await report.getPages()).find((p: any) => p.isActive);
            const visuals = (await active.getVisuals()).filter((v: any) => v.layout?.displayState?.mode !== 1);
            // Decorations are drawn with the page: only those that say when they are.
            const DECOR = ["shape", "textbox", "image", "actionButton", "basicShape", "group"];
            const list = visuals.map((v: any) => ({ name: v.name, type: v.type, title: v.title, at: drawn.get(v.name) })).filter((v: any) => v.at !== undefined || !DECOR.includes(v.type));
            if (!rendered && list.some((v: any) => v.at === undefined) && since() < patience) return void ((over = false), setTimeout(finish, 500));
            resolve({ t0, loaded, rendered: rendered || Math.max(0, ...drawn.values()), page: { name: active.name, displayName: active.displayName }, visuals: list, errors: [...errors] });
          } catch (e) {
            reject(e instanceof Error ? e : new Error(JSON.stringify(e)));
          }
        };
        setTimeout(finish, patience);
        report.on("loaded", () => (loaded = since()));
        report.on("visualRendered", (e: any) => e.detail?.name && drawn.set(e.detail.name, since()));
        report.on("rendered", () => ((rendered = since()), setTimeout(finish, 300)));
        report.on("error", (e: any) => {
          const text = `${e.detail?.message ?? ""} ${e.detail?.detailedMessage ?? ""}`.trim();
          if (loaded || (/visual|query/i.test(text) && !/LoadReport/i.test(text))) return void errors.add(text.slice(0, 300));
          over = true;
          reject(new Error(text || "Could not load the report"));
        });
      }),
    { id: o.id, url: o.url, token: o.token, pageName: o.pageName, patience: o.patience ?? 60_000 },
  );

/** Opens a page of a report `runs` times: the first in a browser that has never seen Power BI, the others with its files already there. */
export async function timeReport(ref: Ref, o: { page?: string; runs: number; signal?: AbortSignal; onRun?: (n: number) => void }): Promise<Opening[]> {
  const context = await (await sharedBrowser()).newContext({ viewport: { width: 1280, height: 720 } });
  const out: Opening[] = [];
  try {
    for (let n = 1; n <= o.runs; n++) {
      o.signal?.throwIfAborted();
      o.onRun?.(n);
      const page = await reportPage(context, 1280, 720);
      const calls: Promise<{ at: number; list: QueryTime[] }>[] = [];
      const finished = async (r: Request) => {
        const t = r.timing();
        const body = await (await r.response())?.text().catch(() => "");
        const ms = Math.max(0, Math.round(t.responseEnd));
        return { at: t.startTime, list: queriesOf(r.postData(), body, 0, ms, body?.length ?? 0) };
      };
      page.on("requestfinished", (r) => void (r.method() === "POST" && /\/query(data)?(\?|$)/i.test(r.url()) && calls.push(finished(r).catch(() => ({ at: 0, list: [] })))));
      try {
        const d = await drawReport(page, { id: ref.id, url: embedUrl(ref), token: await accessToken("powerbi"), pageName: o.page });
        const queries = (await Promise.all(calls)).flatMap((c) => c.list.map((q) => ({ ...q, start: Math.max(0, Math.round(c.at - d.t0)) })));
        const { t0: _t0, visuals, ...rest } = d;
        out.push({
          ...rest, queries,
          visuals: visuals.map((v) => {
            const own = queries.filter((q) => q.visual === v.name);
            return { ...v, queries: own.length, ...(own.length ? { wait: Math.max(...own.map((q) => q.start + q.ms)) - Math.min(...own.map((q) => q.start)) } : {}), ...(own.some((q) => q.dax !== undefined) ? { dax: own.reduce((s, q) => s + (q.dax ?? 0), 0) } : {}) };
          }),
        });
      } finally {
        await page.close().catch(() => undefined);
      }
    }
  } finally {
    await context.close().catch(() => undefined);
  }
  return out;
}
