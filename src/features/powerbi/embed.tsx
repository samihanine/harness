/**
 * A Power BI report embedded in the page (powerbi-client), with the Power BI token from the server
 * (refreshed before it expires): in view mode, or in the editor (`edit`: the Builder's editor mode, with
 * powerbi-report-authoring). `ready()` resolves once the report has drawn: the assistant's actions wait
 * for it. The report takes the width of its space when it opens and at each page change.
 */
import { useEffect, useRef, useState } from "react";
import type * as PbiClient from "powerbi-client";
import type { Ref } from "@shared/types";
import { errorText, get } from "@/lib/api";

export type Report = PbiClient.Report;
let lib: Promise<{ pbi: typeof PbiClient; service: PbiClient.service.Service }> | undefined;
export const powerbi = () =>
  (lib ??= import("powerbi-client").then(async (pbi) => {
    // The authoring SDK adds the editing methods to the same client.
    await import("powerbi-report-authoring");
    return { pbi, service: new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory) };
  }));

let token: { token: string; expiresAt: number } | undefined;
export async function embedToken() {
  if (!token || token.expiresAt < Date.now() + 120_000) token = await get("/embed-token");
  return token!.token;
}

export const embedUrl = (ref: Ref) => `https://app.powerbi.com/reportEmbed?reportId=${ref.id}${ref.appId ? `&appId=${ref.appId}` : ref.groupId ? `&groupId=${ref.groupId}` : ""}`;

/**
 * The page as wide as the frame (a tall or wide page scrolls): the "100 %" of the zoom, on load and at each page
 * change. Power BI's zoom is absolute (1 = the page's real size), so it is not reset after fitting; switching the
 * layout away and back makes Power BI fit again even when it already was "fit to width". Returns the fitted zoom.
 */
export async function fitReport(report: Report) {
  const { pbi } = await powerbi();
  const layout = (displayOption: PbiClient.models.DisplayOption) => report.updateSettings({ layoutType: pbi.models.LayoutType.Custom, customLayout: { displayOption } }).catch(() => undefined);
  await layout(pbi.models.DisplayOption.FitToPage);
  await layout(pbi.models.DisplayOption.FitToWidth);
  return report.getZoom().catch(() => 1);
}

export function useEmbed(ref: Ref | undefined, reloadKey = 0, mode: "view" | "edit" = "view") {
  const element = useRef<HTMLDivElement>(null);
  const [report, setReport] = useState<Report>();
  const [error, setError] = useState<string>();
  const [loading, setLoading] = useState(false);
  // Loaded again on request, its view (page, filters, slicers) kept: a report Power BI left blank is drawn anew.
  const [again, setAgain] = useState(0);
  const keptView = useRef<string>(undefined);
  // Resolved when the report has drawn (re-created at each load).
  const readyRef = useRef<{ promise: Promise<void>; resolve: () => void; reject: (e: Error) => void }>(undefined);
  const newReady = () => {
    let resolve!: () => void, reject!: (e: Error) => void;
    const promise = new Promise<void>((res, rej) => ((resolve = res), (reject = rej)));
    promise.catch(() => undefined);
    readyRef.current = { promise, resolve, reject };
  };
  if (!readyRef.current) newReady();
  useEffect(() => {
    const el = element.current;
    if (!ref || !el) return;
    let cancelled = false;
    newReady();
    setReport(undefined);
    setError(undefined);
    setLoading(true);
    // The server opens the same report in its headless browser: the assistant's first look is then quick.
    void fetch("/api/powerbi/warm", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: ref.id, groupId: ref.groupId, appId: ref.appId }) }).catch(() => undefined);
    let refresh: ReturnType<typeof setInterval> | undefined;
    void (async () => {
      try {
        const { pbi, service } = await powerbi();
        service.reset(el);
        const edit = mode === "edit";
        const r = service.embed(el, {
          type: "report",
          id: ref.id,
          embedUrl: embedUrl(ref),
          accessToken: await embedToken(),
          tokenType: pbi.models.TokenType.Aad,
          permissions: edit ? pbi.models.Permissions.All : pbi.models.Permissions.Read,
          viewMode: edit ? pbi.models.ViewMode.Edit : pbi.models.ViewMode.View,
          settings: { panes: { filters: { visible: true, expanded: false }, pageNavigation: { visible: true } }, background: pbi.models.BackgroundType.Default, layoutType: pbi.models.LayoutType.Custom, customLayout: { displayOption: pbi.models.DisplayOption.FitToWidth } },
        }) as Report;
        let first = true;
        r.on("loaded", async () => {
          if (cancelled) return;
          // The first view, to come back to (reset_view).
          (r as Report & { initialState?: string }).initialState = (await r.bookmarksManager.capture().catch(() => undefined))?.state;
          if (keptView.current) await r.bookmarksManager.applyState(keptView.current).catch(() => undefined);
          keptView.current = undefined;
          setReport(r);
          void fitReport(r);
        });
        r.on("rendered", () => {
          if (cancelled || !first) return;
          first = false;
          setLoading(false);
          readyRef.current?.resolve();
        });
        r.on("error", (e) => {
          const d = e.detail as { message?: string; detailedMessage?: string };
          const message = d?.detailedMessage ?? d?.message ?? "Could not load the report";
          if (!cancelled) (setError(message), setLoading(false), readyRef.current?.reject(new Error(message)));
        });
        refresh = setInterval(async () => {
          if (token && token.expiresAt < Date.now() + 300_000) await r.setAccessToken(await embedToken()).catch(() => undefined);
        }, 60_000);
      } catch (e) {
        if (!cancelled) (setError(errorText(e)), setLoading(false), readyRef.current?.reject(new Error(errorText(e))));
      }
    })();
    return () => {
      cancelled = true;
      clearInterval(refresh);
      void powerbi().then(({ service }) => service.reset(el));
    };
  }, [ref?.id, ref?.groupId, ref?.appId, reloadKey, mode, again]); // eslint-disable-line react-hooks/exhaustive-deps
  /** Waits for the report to draw (60 s at most). */
  const ready = () =>
    Promise.race([readyRef.current!.promise, new Promise<void>((_, reject) => setTimeout(() => reject(new Error("The report on screen did not finish loading in 60 s.")), 60_000))]);
  /** Loads the report again where it was (its page, filters and slicers). */
  const reload = async () => {
    keptView.current = await captureView(report).catch(() => undefined);
    setAgain((n) => n + 1);
  };
  return { element, report, error, loading, ready, reload };
}

/** A conversation's kept view (bookmark state) shown again, once the report it is about is the one on screen. */
export async function showView(report: () => Report | undefined, id: string, ready: () => Promise<void>, state: string) {
  const until = Date.now() + 60_000;
  while (Date.now() < until && report()?.getId() !== id) await new Promise((r) => setTimeout(r, 300));
  await ready();
  await report()?.bookmarksManager.applyState(state);
}

/** The report's view now (page, filters, slicers) as a bookmark state. */
export const captureView = async (report: Report | undefined) => (report ? (await report.bookmarksManager.capture()).state : undefined);
