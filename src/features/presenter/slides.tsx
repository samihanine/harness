/**
 * The Presenter's drawing in the app: a slide from its layout and content (the same HTML the server pictures
 * and prints), scaled to its box; the layouts are the files of .local/layouts (read from the server).
 *
 * Power BI views: each report page is one picture (taken once by the server for every slide on that page) that the
 * slides cut with HTML — a deck loads each page once, and coming back to a slide or a tab shows it at once (the
 * pictures and the places of the visuals are kept for the whole session, until "Refresh Power BI"). Over each view,
 * what is happening: the page loading, its sections being located, or why it could not be zoomed or loaded.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore } from "react";
import { AlertTriangleIcon, Loader2Icon, RotateCwIcon } from "lucide-react";
import { resolveSlide, slideHtml, SLIDE, zoneKeys, type Box, type Drawn, type SlideContent, type Template, type Zones } from "@shared/slides";
import { ApiError, errorText, post } from "@/lib/api";
import { useRows } from "@/lib/db";
import { get } from "@/lib/api";

/** Where a picture of a slide is read from in the app. */
export const srcUrl = (src: string) => (src.startsWith("asset:") ? `/api/assets/template/${src.slice(6)}` : src.startsWith("layout:") ? `/api/layouts/media/${src.slice(7)}` : src.startsWith("file:") ? `/api/files/${src.slice(5)}` : src.startsWith("project:") ? `/api/project-pictures/${src.slice(8)}` : src);

/** A layout as the engine draws it, with its row's id. */
export type Layout = Template & { rowId: number; key: string; public?: boolean };
/** The layouts the user may use (`L<id>`: the keys of the decks), favorites first; read again when the tables change. */
export function useTemplates(): Layout[] {
  const { data } = useRows("layout", undefined, { limit: 1 });
  const [items, setItems] = useState<Layout[]>([]);
  useEffect(() => void get<Layout[]>("/layouts").then(setItems, () => undefined), [data]);
  return items;
}

/* ------------------------------ Power BI: one store for every view ------------------------------ */

type Pic = { status: "loading" | "ok" | "error"; error?: string };
type State = {
  /** Sizes of pictures and report pages, places of visuals. */
  zones: Zones;
  /** Why a link could not be placed (report unreadable, page or visual not found). */
  errors: Record<string, string>;
  /** Links being asked of the server. */
  pending: ReadonlySet<string>;
  /** Pictures of Power BI views by address: loading, shown, or why not. */
  pics: Record<string, Pic>;
  /** "Refresh Power BI": pictures and places not older than this. */
  since: number;
  /** A view tried again: its pictures not older than this. */
  retried: Record<string, number>;
};
let state: State = { zones: {}, errors: {}, pending: new Set(), pics: {}, since: 0, retried: {} };
let generation = 0;
const asked = new Set<string>();
/** The pictures loaded so far, kept: the browser keeps them decoded and shows them again at once. */
const images = new Map<string, HTMLImageElement>();
const subs = new Set<() => void>();
const set = (next: Partial<State>) => {
  state = { ...state, ...next };
  subs.forEach((s) => s());
};
const subscribe = (l: () => void) => (subs.add(l), () => void subs.delete(l));
export const usePowerbiState = () => useSyncExternalStore(subscribe, () => state);

/** The address of a Power BI view's picture: a page (`region` none: the slides cut it) or a part of it. */
export const powerbiUrl = (url: string, region?: Box) => {
  const since = Math.max(state.since, state.retried[url] ?? 0);
  return `/api/slides/powerbi?url=${encodeURIComponent(url)}${region ? `&region=${[region.x, region.y, region.w, region.h].map((n) => Math.round(n * 10000) / 10000).join(",")}` : ""}${since ? `&since=${since}` : ""}`;
};

/*
 * The Assistant server not answering (restarting after a change, stopped a moment: 502 / 503 / 504 from the proxy, or no
 * connection) is not an answer about the report: asked again a few times before saying so.
 */
const RETRIES = [2_000, 5_000, 10_000];
const unreachable = (status?: number) => status === undefined || status === 502 || status === 503 || status === 504;
const noAnswer = (status?: number) => `The Assistant server did not answer${status ? ` (${status})` : ""}: it may have been restarting. Try again.`;

/** The places of these links asked of the server (once each; a retry asks again, read fresh). */
function askZones(keys: string[], since = state.since, attempt = 0) {
  const missing = [...new Set(keys)].filter((k) => k && !asked.has(k));
  if (!missing.length) return;
  missing.forEach((k) => asked.add(k));
  const gen = generation;
  set({ pending: new Set([...state.pending, ...missing]) });
  const settle = (zones: Zones, errors: Record<string, string>) => {
    if (gen !== generation) return;
    const pending = new Set(state.pending);
    const next = { ...state.errors };
    for (const k of missing) (pending.delete(k), delete next[k]);
    set({ zones: { ...state.zones, ...zones }, errors: { ...next, ...errors }, pending });
  };
  void post<{ zones: Zones; errors: Record<string, string> }>("/slides/zones", { keys: missing, since }).then(
    (r) => settle(r.zones ?? {}, r.errors ?? {}),
    (e) => {
      const status = e instanceof ApiError ? e.status : undefined;
      // No answer: still "locating", asked again shortly.
      if (unreachable(status) && attempt < RETRIES.length && gen === generation) {
        missing.forEach((k) => asked.delete(k));
        return void setTimeout(() => gen === generation && askZones(missing, since, attempt + 1), RETRIES[attempt]);
      }
      // The whole request failed (server stopped, not signed in): every link says why, a retry asks again.
      settle({}, Object.fromEntries(missing.map((k) => [k, unreachable(status) ? noAnswer(status) : `The report could not be read: ${errorText(e)}`])));
    },
  );
}

const setPic = (src: string, p: Pic) => set({ pics: { ...state.pics, [src]: p } });

/** A picture loaded once for the session; if it fails, the server says why (it remembers the failure a moment). */
function askPicture(src: string, attempt = 0) {
  if (attempt === 0) {
    if (state.pics[src]) return;
    setPic(src, { status: "loading" });
  }
  const gen = generation;
  const img = new Image();
  images.set(src, img);
  img.onload = () => setPic(src, { status: "ok" });
  img.onerror = async () => {
    let status: number | undefined;
    let error: string | undefined;
    try {
      const r = await fetch(src);
      // Ready by now (the first answer was lost): shown.
      if (r.ok) return void setPic(src, { status: "ok" });
      status = r.status;
      error = ((await r.json().catch(() => ({}))) as { error?: string }).error;
    } catch {
      status = undefined;
    }
    if (gen !== generation) return;
    if (!error && unreachable(status) && attempt < RETRIES.length) return void setTimeout(() => gen === generation && askPicture(src, attempt + 1), RETRIES[attempt]);
    images.delete(src);
    setPic(src, { status: "error", error: error ?? (unreachable(status) ? noAnswer(status) : `Error ${status}`) });
  };
  img.src = src;
}

/** A Power BI picture that has drawn on a slide: shown, whatever an earlier request said. */
function pictureShown(src: string) {
  if (state.pics[src]?.status !== "ok") setPic(src, { status: "ok" });
}

/** Every Power BI picture and place asked again (the reports have new data, or a report changed). */
export function refreshPowerbi() {
  generation++;
  asked.clear();
  images.clear();
  set({ zones: Object.fromEntries(Object.entries(state.zones).filter(([k]) => !/^https:/i.test(k))), errors: {}, pending: new Set(), pics: {}, since: Date.now(), retried: {} });
}

/** One slide's Power BI views tried again: their places (read fresh) and pictures. */
function retry(urls: string[], keys: string[]) {
  const now = Date.now();
  keys.forEach((k) => asked.delete(k));
  set({ retried: { ...state.retried, ...Object.fromEntries(urls.map((u) => [u, now])) } });
  askZones(keys, now);
}

/** The sizes and places a slide needs (asked once for the session), with their errors and those still asked. */
export function useZoneState(keys: string[]) {
  const s = usePowerbiState();
  const wanted = keys.join("\n");
  useEffect(() => askZones(wanted.split("\n")), [wanted]);
  return { zones: s.zones, errors: s.errors, pending: s.pending };
}
export const useZones = (keys: string[]): Zones => useZoneState(keys).zones;

/** The pictures and places of a whole deck asked ahead (its slides then show at once). */
export function usePrefetch(slides: SlideContent[], templates: (c: SlideContent) => Template) {
  const s = usePowerbiState();
  const keys = useMemo(() => slides.flatMap(zoneKeys), [slides]);
  useZoneState(keys);
  const srcs = slides.flatMap((c) => powerbiDrawn(templates(c), c, s.zones).map(pictureOf));
  const wanted = [...new Set(srcs)].join("\n");
  useEffect(() => wanted.split("\n").filter(Boolean).forEach(askPicture), [wanted]);
}

type View = Extract<Drawn, { type: "powerbi" }>;
const powerbiDrawn = (t: Template, c: SlideContent, zones: Zones) => resolveSlide(t, c, zones).filter((d): d is View => d.type === "powerbi");
/** The picture a view is drawn from: its whole page (a part is cut by the HTML), or a visual the report does not place. */
const pictureOf = (d: View) => powerbiUrl(d.url);

/** What is happening on a slide's Power BI view, for its overlay. */
export function viewStatus(d: View, c: SlideContent, s: { errors: Record<string, string>; pending: ReadonlySet<string>; pics?: Record<string, Pic> }) {
  const keys = zoneKeys(c).filter((k) => /^https:/i.test(k));
  const pic = s.pics?.[pictureOf(d)];
  return {
    keys,
    locating: keys.some((k) => s.pending.has(k)),
    problems: [...new Set(keys.map((k) => s.errors[k]).filter(Boolean))],
    loading: !!s.pics && (!pic || pic.status === "loading"),
    failed: pic?.status === "error" ? (pic.error ?? "The picture could not be loaded") : undefined,
  };
}

/** A status over a view: a spinner and what is loading, or an error and its reason, with "Try again". */
export function ViewOverlay({ box, scale, status, onRetry, cover }: { box: Box; scale: number; status: { tone: "busy" | "error" | "warning"; title: string; detail?: string }; onRetry?: () => void; cover?: boolean }) {
  const px = SLIDE.dpi * scale;
  const w = box.w * px;
  const compact = w < 260;
  const Icon = status.tone === "busy" ? Loader2Icon : AlertTriangleIcon;
  const color = status.tone === "busy" ? "text-zinc-600" : status.tone === "error" ? "text-red-700" : "text-amber-700";
  const tip = [status.title, status.detail].filter(Boolean).join(" — ");
  const retryButton = onRetry && (
    // A span: the slide may itself be a button (thumbnails).
    <span role="button" tabIndex={0} onClick={(e) => (e.stopPropagation(), e.preventDefault(), onRetry())} onKeyDown={(e) => e.key === "Enter" && (e.stopPropagation(), onRetry())} className="pointer-events-auto inline-flex cursor-pointer items-center gap-1 rounded-full border border-current/30 bg-white px-2 py-0.5 font-medium hover:bg-zinc-50">
      <RotateCwIcon className="size-3" /> Try again
    </span>
  );
  const place = { left: box.x * px, top: box.y * px, width: w, height: box.h * px };
  if (cover || status.tone !== "warning")
    return (
      <div title={tip} className={`pointer-events-none absolute flex items-center justify-center ${cover ? "bg-white/85 backdrop-blur-[1px]" : ""}`} style={place}>
        {compact ? (
          <span className={`rounded-full bg-white/90 p-1 shadow ${color}`}><Icon className={`size-3.5 ${status.tone === "busy" ? "animate-spin" : ""}`} /></span>
        ) : (
          <div className={`flex max-w-[85%] flex-col items-center gap-1.5 rounded-xl bg-white/95 px-4 py-3 text-center text-[12px] shadow-md ${color}`}>
            <div className="flex items-center gap-2 font-semibold"><Icon className={`size-4 shrink-0 ${status.tone === "busy" ? "animate-spin" : ""}`} />{status.title}</div>
            {status.detail && <div className="line-clamp-4 text-[11px] leading-snug text-zinc-600">{status.detail}</div>}
            {retryButton}
          </div>
        )}
      </div>
    );
  // A warning (the view drew, but not zoomed or not encircled): a band at the bottom of the view.
  return (
    <div title={tip} className="pointer-events-none absolute flex items-end" style={place}>
      {compact ? (
        <span className={`m-1 rounded-full bg-white/90 p-1 shadow ${color}`}><Icon className="size-3.5" /></span>
      ) : (
        <div className={`m-2 flex w-full items-center gap-2 rounded-lg border border-amber-300 bg-amber-50/95 px-3 py-1.5 text-[11.5px] shadow-sm ${color}`}>
          <Icon className="size-4 shrink-0" />
          <span className="min-w-0 flex-1 leading-snug"><b>{status.title}</b>{status.detail ? ` — ${status.detail}` : ""}</span>
          {retryButton}
        </div>
      )}
    </div>
  );
}

/** The overlay of a view from its status (nothing once it shows as asked). */
function statusOf(st: ReturnType<typeof viewStatus>, live = false) {
  if (st.locating) return { tone: "busy" as const, title: "Locating the sections on the report page…", detail: "Reading the report's pages and visuals (once per report).", cover: true };
  if (st.failed) return { tone: "error" as const, title: "Power BI page unavailable", detail: st.failed, cover: true };
  if (st.loading) return { tone: "busy" as const, title: live ? "Loading the live report…" : "Loading the Power BI page…", detail: "Pictured once for every slide of this page — the first time can take up to a minute.", cover: true };
  if (st.problems.length) return { tone: "warning" as const, title: "Shown without zoom or marks", detail: st.problems.join(" · "), cover: false };
  return undefined;
}

/** One slide drawn at the width of its box (16:9); `overlays`: the state of its Power BI views over them. */
export function SlideView({ template, content, className, live, layer, overlays = true }: { template: Template; content: SlideContent; className?: string; live?: boolean; layer?: "all" | "base" | "over"; overlays?: boolean }) {
  const box = useRef<HTMLDivElement>(null);
  const [width, setWidth] = useState(0);
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setWidth(el.clientWidth));
    ro.observe(el);
    setWidth(el.clientWidth);
    // A Power BI picture drawn on the slide (the HTML's own <img>): its view is shown, even if a first request failed.
    const loaded = (e: Event) => {
      const src = e.target instanceof HTMLImageElement ? e.target.getAttribute("src") : null;
      if (src?.startsWith("/api/slides/powerbi")) pictureShown(src);
    };
    el.addEventListener("load", loaded, true);
    return () => (ro.disconnect(), el.removeEventListener("load", loaded, true));
  }, []);
  const s = usePowerbiState();
  const { zones: known } = useZoneState(zoneKeys(content));
  const views = useMemo(() => (layer === "over" ? [] : powerbiDrawn(template, content, known)), [template, content, known, layer]);
  const srcs = live ? "" : views.map(pictureOf).join("\n");
  useEffect(() => srcs.split("\n").filter(Boolean).forEach(askPicture), [srcs]);
  // `since` / `retried` change the pictures' addresses.
  const html = useMemo(() => slideHtml(template, content, { src: srcUrl, powerbi: (u, r) => (live ? undefined : powerbiUrl(u, r)), zones: known, scale: width / 1280, layer, cropPowerbi: true }), [template, content, width, live, known, layer, s.since, s.retried]); // eslint-disable-line react-hooks/exhaustive-deps
  const scale = width / 1280;
  return (
    <div ref={box} className={className} style={{ aspectRatio: "16 / 9", overflow: "hidden", position: "relative" }}>
      <div dangerouslySetInnerHTML={{ __html: width ? html : "" }} />
      {overlays &&
        !live &&
        width > 0 &&
        views.map((d, k) => {
          const st = viewStatus(d, content, s);
          const o = statusOf(st);
          return o && <ViewOverlay key={k} box={d} scale={scale} status={o} cover={o.cover} onRetry={o.tone === "busy" ? undefined : () => retry([d.url, ...content.powerbi], st.keys)} />;
        })}
    </div>
  );
}

export { statusOf, retry as retryView };
