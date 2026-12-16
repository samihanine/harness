/**
 * The Preview tab: every slide in a gallery, and the presentation in full screen (arrows, Esc) from the chosen slide or
 * the first (the screen's Present button). The Power BI
 * views of the slides are live in full screen — the real report, interactive — over their place on the slide;
 * the PowerPoint keeps pictures of them.
 *
 * Each report is embedded once for the whole presentation: going from slide to slide only moves and cuts that same
 * embed (a part of the page is a window on it), and changes its page when a slide shows another one — the report
 * is never loaded again. The next slide's reports are opened ahead. Until a live view has drawn, the slide's picture
 * shows under it, with what is loading (or why it could not) over it.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { AlertTriangleIcon, ChevronLeftIcon, ChevronRightIcon, Loader2Icon, PlayIcon, XIcon } from "lucide-react";
import { pageLink, resolveSlide, SLIDE, templateOf, zoneKeys, type Box, type Drawn, type SlideContent, type Template, type Zones } from "@shared/slides";
import type { Ref } from "@shared/types";
import { Button } from "@/components/ui/button";
import { embedToken, embedUrl, powerbi, type Report } from "@/features/powerbi/embed";
import { errorText, post } from "@/lib/api";
import { retryView, SlideView, statusOf, usePowerbiState, usePrefetch, useZoneState, viewStatus, ViewOverlay } from "./slides";

type Resolved = { url: string; ref?: Ref; pageName?: string; visualName?: string; error?: string };
type View = Extract<Drawn, { type: "powerbi" }>;
/** Where a report's live embed shows on a slide: its box (inches), the part of the page, the page and its size. */
type Target = { ref: Ref; box: Box; region?: Box; page: { w: number; h: number }; pageName?: string };
type Live = { s: "loading" | "ready" | "error"; error?: string };

const settings = (pbi: Awaited<ReturnType<typeof powerbi>>["pbi"]) => ({ panes: { filters: { visible: false }, pageNavigation: { visible: false } }, background: pbi.models.BackgroundType.Transparent });
/** A visual or query that cannot draw does not make the whole report unavailable. */
const minor = (text: string) => /visual|query/i.test(text) && !/LoadReport/i.test(text);

/**
 * One report, embedded once and kept: shown at its target (cut to its part of the page, scaled), or hidden (opened
 * ahead for a next slide, or waiting for a slide that shows it again). A new page is set on the same embed.
 */
function LiveReport({ target, visible, scale, onStatus }: { target: Target; visible: boolean; scale: number; onStatus: (id: string, s: Live) => void }) {
  const el = useRef<HTMLDivElement>(null);
  const live = useRef<{ report?: Report; loaded: boolean; page?: string }>({ loaded: false });
  const want = useRef(target.pageName);
  want.current = target.pageName;
  const [status, setStatus] = useState<Live>({ s: "loading" });
  const id = target.ref.id;
  const stall = useRef<ReturnType<typeof setTimeout>>(undefined);
  // The page the slide shows, set on the embed (never a new embed).
  const sync = () => {
    const l = live.current;
    if (!l.report || !l.loaded || !want.current || want.current === l.page) return;
    l.page = want.current;
    setStatus((st) => (st.s === "error" ? st : { s: "loading" }));
    // A page that draws nothing new sends no "rendered": shown after a while anyway.
    clearTimeout(stall.current);
    stall.current = setTimeout(() => setStatus((st) => (st.s === "loading" ? { s: "ready" } : st)), 15_000);
    l.report.setPage(want.current).catch((e) => setStatus({ s: "error", error: `Page "${want.current}": ${errorText(e)}` }));
  };
  useEffect(() => {
    const div = el.current;
    if (!div) return;
    let gone = false;
    let refresh: ReturnType<typeof setInterval> | undefined;
    void (async () => {
      const { pbi, service } = await powerbi();
      const token = await embedToken();
      if (gone) return;
      live.current = { loaded: false, page: want.current };
      const r = service.embed(div, { type: "report", id, embedUrl: embedUrl(target.ref), accessToken: token, tokenType: pbi.models.TokenType.Aad, permissions: pbi.models.Permissions.Read, viewMode: pbi.models.ViewMode.View, pageName: want.current, settings: { ...settings(pbi), layoutType: pbi.models.LayoutType.Custom, customLayout: { displayOption: pbi.models.DisplayOption.FitToPage } } } as never) as Report;
      live.current.report = r;
      r.on("loaded", () => {
        if (gone) return;
        live.current.loaded = true;
        sync();
      });
      r.on("pageChanged", (e) => {
        const name = (e.detail as { newPage?: { name?: string } })?.newPage?.name;
        if (name) live.current.page = name;
      });
      r.on("rendered", () => {
        if (gone) return;
        clearTimeout(stall.current);
        setStatus({ s: "ready" });
      });
      r.on("error", (e) => {
        const d = e.detail as { message?: string; detailedMessage?: string };
        const text = `${d?.message ?? ""} ${d?.detailedMessage ?? ""}`.trim();
        if (gone || minor(text)) return;
        setStatus({ s: "error", error: d?.detailedMessage ?? d?.message ?? "Could not load the report" });
      });
      refresh = setInterval(async () => void (await r.setAccessToken(await embedToken()).catch(() => undefined)), 5 * 60_000);
    })().catch((e) => !gone && setStatus({ s: "error", error: errorText(e) }));
    return () => {
      gone = true;
      clearInterval(refresh);
      clearTimeout(stall.current);
      void powerbi().then(({ service }) => service.reset(div));
    };
  }, [id]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(sync, [target.pageName]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => onStatus(id, status), [status]); // eslint-disable-line react-hooks/exhaustive-deps

  // The page drawn at its own size, then scaled and moved so that its part fills the box (Power BI lays nothing out again).
  const px = SLIDE.dpi * scale;
  const P = target.page;
  const reg = target.region ?? { x: 0, y: 0, w: 1, h: 1 };
  const bw = target.box.w * px, bh = target.box.h * px;
  const k = Math.min(bw / (reg.w * P.w), bh / (reg.h * P.h));
  const ox = (bw - reg.w * P.w * k) / 2 - reg.x * P.w * k;
  const oy = (bh - reg.h * P.h * k) / 2 - reg.y * P.h * k;
  const shown = visible && status.s === "ready";
  return (
    <div className="absolute overflow-hidden" style={{ left: target.box.x * px, top: target.box.y * px, width: bw, height: bh, opacity: shown ? 1 : 0, pointerEvents: shown ? "auto" : "none", transition: "opacity 200ms", zIndex: visible ? 1 : 0 }}>
      <div ref={el} className="absolute top-0 left-0 bg-white [&_iframe]:border-0" style={{ width: P.w, height: P.h, transform: `translate(${ox}px, ${oy}px) scale(${k})`, transformOrigin: "0 0" }} />
    </div>
  );
}

/** A visual the report's structure does not place: embedded alone for its slide. */
function LiveVisual({ view, box, scale }: { view: Resolved; box: Box; scale: number }) {
  const el = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const div = el.current;
    if (!div || !view.ref) return;
    let gone = false;
    void (async () => {
      const { pbi, service } = await powerbi();
      const token = await embedToken();
      if (gone) return;
      service.embed(div, { type: "visual", id: view.ref!.id, embedUrl: embedUrl(view.ref!), accessToken: token, tokenType: pbi.models.TokenType.Aad, pageName: view.pageName, visualName: view.visualName, settings: settings(pbi) } as never);
    })();
    return () => {
      gone = true;
      void powerbi().then(({ service }) => service.reset(div));
    };
  }, [view.ref?.id, view.pageName, view.visualName]); // eslint-disable-line react-hooks/exhaustive-deps
  const px = SLIDE.dpi * scale;
  return <div ref={el} className="absolute z-[1] overflow-hidden bg-white [&_iframe]:border-0" style={{ left: box.x * px, top: box.y * px, width: box.w * px, height: box.h * px }} />;
}

/** A slide's live views: one per report (a second view of the same report keeps its picture), visuals not placed apart. */
function liveOf(t: Template, c: SlideContent, zones: Zones, views: Record<string, Resolved>) {
  const reports: Record<string, Target> = {};
  const visuals: { view: Resolved; box: Box }[] = [];
  const drawn = resolveSlide(t, c, zones).filter((d): d is View => d.type === "powerbi");
  const of = new Map<View, string>();
  for (const d of drawn) {
    const v = views[d.url];
    if (!v?.ref) continue;
    if (v.visualName && !d.region) {
      visuals.push({ view: v, box: d });
      continue;
    }
    if (reports[v.ref.id]) continue;
    reports[v.ref.id] = { ref: v.ref, box: { x: d.x, y: d.y, w: d.w, h: d.h }, region: d.region, page: d.page ?? { w: 1280, h: 720 }, pageName: v.pageName };
    of.set(d, v.ref.id);
  }
  return { drawn, reports, visuals, of };
}

/** A small line at the bottom of a view: the live report loading, or why it is not live. */
function Pill({ box, scale, live }: { box: Box; scale: number; live: Live }) {
  const px = SLIDE.dpi * scale;
  const error = live.s === "error";
  return (
    <div className="pointer-events-none absolute z-[2] flex items-end" style={{ left: box.x * px, top: box.y * px, width: box.w * px, height: box.h * px }}>
      <div title={live.error} className={`m-2 flex max-w-[90%] items-center gap-1.5 rounded-full px-3 py-1 text-[12px] shadow ${error ? "bg-red-50 text-red-700" : "bg-black/70 text-white"}`}>
        {error ? <AlertTriangleIcon className="size-3.5 shrink-0" /> : <Loader2Icon className="size-3.5 shrink-0 animate-spin" />}
        <span className="truncate">{error ? `Live report unavailable (picture shown): ${live.error}` : "Loading the live report…"}</span>
      </div>
    </div>
  );
}

export function FullScreen({ slides, templates, start, onClose }: { slides: SlideContent[]; templates: Template[]; start: number; onClose: () => void }) {
  const [i, setI] = useState(start);
  const [size, setSize] = useState({ w: 0, h: 0 });
  const [views, setViews] = useState<Record<string, Resolved>>({});
  const [lives, setLives] = useState<Record<string, Live>>({});
  const root = useRef<HTMLDivElement>(null);
  const tpl = (c: SlideContent) => templateOf(templates, c.template);
  // Every page and place of the deck asked ahead: the next slides show at once.
  usePrefetch(slides, tpl);
  useEffect(() => {
    const el = root.current!;
    void el.requestFullscreen?.().catch(() => undefined);
    const key = (e: KeyboardEvent) => {
      if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") setI((x) => Math.min(slides.length - 1, x + 1));
      if (e.key === "ArrowLeft" || e.key === "PageUp") setI((x) => Math.max(0, x - 1));
      if (e.key === "Escape") onClose();
    };
    const resize = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    const exit = () => !document.fullscreenElement && onClose();
    resize();
    window.addEventListener("keydown", key);
    window.addEventListener("resize", resize);
    document.addEventListener("fullscreenchange", exit);
    // The Power BI links of the deck (and their pages): their report, page and visual names, for the live views.
    const urls = [...new Set(slides.flatMap((c) => c.powerbi.flatMap((u) => [u, pageLink(u)])))];
    if (urls.length) void post<Resolved[]>("/slides/resolve", { urls }).then((r) => setViews(Object.fromEntries(r.map((x) => [x.url, x]))), () => undefined);
    return () => {
      window.removeEventListener("keydown", key);
      window.removeEventListener("resize", resize);
      document.removeEventListener("fullscreenchange", exit);
      if (document.fullscreenElement) void document.exitFullscreen().catch(() => undefined);
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const w = Math.min(size.w, (size.h * 16) / 9);
  const scale = w / 1280;
  const c = slides[i];
  const t = tpl(c);
  const s = usePowerbiState();
  const { zones: known, pending } = useZoneState(zoneKeys(c));
  const now = liveOf(t, c, known, views);
  const next = slides[i + 1] ? liveOf(tpl(slides[i + 1]), slides[i + 1], known, views) : undefined;
  // Until its sections are located, a slide's live view would show the wrong part: it waits.
  const located = !zoneKeys(c).some((k) => pending.has(k));

  // Reports embedded so far (kept until the end), and where each one was last placed.
  const placed = useRef<Record<string, Target>>({});
  const [mounted, setMounted] = useState<string[]>([]);
  for (const [id, tg] of Object.entries({ ...next?.reports, ...now.reports })) placed.current[id] = tg;
  const wanted = [...Object.keys(now.reports), ...Object.keys(next?.reports ?? {})].join(",");
  useEffect(() => {
    const ids = wanted.split(",").filter(Boolean);
    setMounted((m) => (ids.every((x) => m.includes(x)) ? m : [...new Set([...m, ...ids])]));
  }, [wanted]);
  const onStatus = useMemo(() => (id: string, st: Live) => setLives((l) => ({ ...l, [id]: st })), []);

  return (
    <div ref={root} className="fixed inset-0 z-50 flex items-center justify-center bg-black">
      <div className="relative" style={{ width: w, height: (w * 9) / 16 }}>
        <SlideView template={t} content={c} className="absolute inset-0" layer="base" overlays={false} />
        {mounted.map((id) => placed.current[id] && <LiveReport key={id} target={now.reports[id] ?? placed.current[id]} visible={!!now.reports[id] && located} scale={scale} onStatus={onStatus} />)}
        {located && now.visuals.map((v, k) => <LiveVisual key={`${i}-${k}`} view={v.view} box={v.box} scale={scale} />)}
        <div className="pointer-events-none absolute inset-0 z-[2]">
          <SlideView template={t} content={c} className="absolute inset-0" layer="over" />
        </div>
        {/* What is loading, or why a view is not zoomed or not live, over the views. */}
        <div className="pointer-events-none absolute inset-0 z-[3]">
          {now.drawn.map((d, k) => {
            const st = viewStatus(d, c, s);
            const id = now.of.get(d);
            const live = id ? lives[id] : undefined;
            const pic = statusOf(st);
            // A live view that drew replaces the picture: only a missing zoom or mark is still said.
            const o = live?.s === "ready" && pic?.tone !== "warning" && !st.locating ? undefined : pic;
            const resolveError = views[d.url]?.error;
            return (
              <div key={k}>
                {o && <ViewOverlay box={d} scale={scale} status={o} cover={o.cover} onRetry={o.tone === "busy" ? undefined : () => retryView([d.url, ...c.powerbi], st.keys)} />}
                {!st.locating && live && live.s !== "ready" && <Pill box={d} scale={scale} live={live} />}
                {!st.locating && !live && resolveError && <Pill box={d} scale={scale} live={{ s: "error", error: resolveError }} />}
              </div>
            );
          })}
        </div>
      </div>
      <div className="absolute right-4 bottom-4 z-[4] flex items-center gap-1 rounded-full bg-white/10 px-2 py-1 text-white opacity-30 transition-opacity hover:opacity-100">
        <button onClick={() => setI(Math.max(0, i - 1))} className="p-1.5" aria-label="Previous"><ChevronLeftIcon className="size-5" /></button>
        <span className="text-[13px] tabular-nums">{i + 1} / {slides.length}</span>
        <button onClick={() => setI(Math.min(slides.length - 1, i + 1))} className="p-1.5" aria-label="Next"><ChevronRightIcon className="size-5" /></button>
        <button onClick={onClose} className="p-1.5" aria-label="Exit"><XIcon className="size-5" /></button>
      </div>
    </div>
  );
}

/** The Preview tab: every slide in a gallery; one is chosen (a click), then presented from it (a double click, or the button). */
export function Preview({ slides, templates, onPresent }: { slides: SlideContent[]; templates: Template[]; onPresent: (from: number) => void }) {
  const [chosen, setChosen] = useState(0);
  const at = Math.min(chosen, Math.max(0, slides.length - 1));
  const hasPowerbi = slides.some((c) => c.powerbi.length);
  return (
    <div className="flex flex-col gap-4 p-6">
      <div className="flex items-center gap-2">
        <div className="flex-1 text-[13px] text-muted-foreground">{slides.length} slides · a click chooses a slide, a double click presents from it{hasPowerbi ? " · Power BI views live in full screen" : ""}</div>
        <Button variant="dark" size="sm" disabled={!slides.length} onClick={() => onPresent(at)}><PlayIcon /> Present from slide {slides.length ? at + 1 : ""}</Button>
      </div>
      <div className="grid gap-4 sm:grid-cols-2 2xl:grid-cols-3">
        {slides.map((c, i) => (
          <button key={i} onClick={() => setChosen(i)} onDoubleClick={() => onPresent(i)} className="group text-left" title="Double click: present from this slide">
            <SlideView template={templateOf(templates, c.template)} content={c} className={`rounded-xl border-2 shadow-[0_1px_4px_rgba(0,0,0,0.06)] transition-transform group-hover:-translate-y-0.5 ${i === at ? "border-primary" : "border-transparent"}`} />
            <div className={`mt-1 text-[12px] ${i === at ? "font-medium text-primary" : "text-muted-foreground"}`}>{i + 1}{c.title ? ` · ${c.title}` : ""}</div>
          </button>
        ))}
      </div>
    </div>
  );
}
