/**
 * A Power BI page alone, to put in an iframe: /iframe/powerbi?report=…&page=…[&x=…&y=…&w=…&h=…]. The report is found in
 * the library (its row id or its Power BI id), the page in its pages (its Power BI name, or its display name). x, y, w, h
 * are a rectangle of the page in its own pixels (as the report's visuals are placed): only that part is shown, scaled to
 * fill the frame; without them the whole page is (its size from the library, then from Power BI once it has loaded).
 * Nothing else is drawn: no rail, no header, no Power BI pane. Unknown report or page: a grey "not found" box.
 */
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { embedToken, embedUrl, powerbi, type Report } from "@/features/powerbi/embed";
import { embedRef, readTable, type ReportRow } from "@/lib/db";
import { errorText } from "@/lib/api";

type Search = { report?: string; page?: string; x?: number; y?: number; w?: number; h?: number };
const text = (v: unknown) => (typeof v === "string" && v.trim() ? v.trim() : typeof v === "number" ? String(v) : undefined);
const num = (v: unknown) => (v === undefined || v === "" ? undefined : Number.isFinite(Number(v)) ? Number(v) : undefined);

export const Route = createFileRoute("/iframe/powerbi")({
  component: PowerBiFrame,
  validateSearch: (q: Record<string, unknown>): Search => ({ report: text(q.report), page: text(q.page), x: num(q.x), y: num(q.y), w: num(q.w), h: num(q.h) }),
});

type PageRow = { id: number; name: string; display_name: string; width: number; height: number };
type Found = { report: ReportRow; page: PageRow };

/** The report and its page as the library knows them, or undefined. */
async function find(report: string, page: string): Promise<Found | undefined> {
  const reports = /^\d+$/.test(report) ? await readTable<ReportRow>("report", { id: Number(report) }) : await readTable<ReportRow>("report", { pbi_id: report });
  const r = reports.rows[0] ?? (await readTable<ReportRow>("report", { pbi_id: report })).rows[0];
  if (!r?.pbi_id) return undefined;
  const byName = await readTable<PageRow>("page", { report_id: r.id, name: page });
  const p = byName.rows[0] ?? (await readTable<PageRow>("page", { report_id: r.id, display_name: page })).rows[0];
  return p ? { report: r, page: p } : undefined;
}

function NotFound({ why }: { why: string }) {
  return (
    <div className="flex h-[200px] w-[400px] items-center justify-center bg-[#e5e5e5] p-4 text-center text-[13px] text-[#555]" style={{ fontFamily: "system-ui, sans-serif" }}>
      {why}
    </div>
  );
}

/** The frame's size, followed. */
function useViewport() {
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight });
  useEffect(() => {
    const on = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    window.addEventListener("resize", on);
    return () => window.removeEventListener("resize", on);
  }, []);
  return size;
}

function PowerBiFrame() {
  const s = Route.useSearch();
  const [found, setFound] = useState<Found | null>();
  const [error, setError] = useState<string>();
  // The page's size: the library's, then Power BI's own once the page has loaded.
  const [pageSize, setPageSize] = useState<{ w: number; h: number }>();
  const el = useRef<HTMLDivElement>(null);
  const viewport = useViewport();

  // A bare page: the app's background and margins are not wanted inside someone else's frame.
  useLayoutEffect(() => {
    const before = document.body.style.cssText;
    document.body.style.cssText = "margin:0;background:transparent;overflow:hidden";
    return () => void (document.body.style.cssText = before);
  }, []);

  useEffect(() => {
    if (!s.report || !s.page) return setFound(null);
    let cancelled = false;
    setFound(undefined);
    find(s.report, s.page).then(
      (f) => !cancelled && (setFound(f ?? null), f && setPageSize({ w: f.page.width, h: f.page.height })),
      () => !cancelled && setFound(null),
    );
    return () => void (cancelled = true);
  }, [s.report, s.page]);

  useEffect(() => {
    const div = el.current;
    const ref = found ? embedRef(found.report) : undefined;
    if (!div || !found || !ref) return;
    let cancelled = false;
    let refresh: ReturnType<typeof setInterval> | undefined;
    void (async () => {
      try {
        const { pbi, service } = await powerbi();
        service.reset(div);
        const r = service.embed(div, {
          type: "report", id: ref.id, embedUrl: embedUrl(ref), accessToken: await embedToken(), tokenType: pbi.models.TokenType.Aad,
          permissions: pbi.models.Permissions.Read, viewMode: pbi.models.ViewMode.View, pageName: found.page.name,
          // At the page's real size: the part shown is then cut and scaled here, and Power BI lays nothing out again.
          settings: { panes: { filters: { visible: false }, pageNavigation: { visible: false } }, background: pbi.models.BackgroundType.Transparent, layoutType: pbi.models.LayoutType.Custom, customLayout: { displayOption: pbi.models.DisplayOption.ActualSize } },
        } as never) as Report;
        r.on("loaded", async () => {
          const page = (await r.getPages().catch(() => [])).find((p) => p.name === found.page.name);
          const size = page?.defaultSize;
          if (!cancelled && size?.width && size.height) setPageSize({ w: size.width, h: size.height });
        });
        r.on("error", (e) => {
          const d = e.detail as { message?: string; detailedMessage?: string };
          if (!cancelled) setError(d?.detailedMessage ?? d?.message ?? "Could not load the report");
        });
        refresh = setInterval(async () => void (await r.setAccessToken(await embedToken()).catch(() => undefined)), 5 * 60_000);
      } catch (e) {
        if (!cancelled) setError(errorText(e));
      }
    })();
    return () => {
      cancelled = true;
      clearInterval(refresh);
      void powerbi().then(({ service }) => service.reset(div));
    };
  }, [found]);

  if (found === null) return <NotFound why={!s.report || !s.page ? "No file found: give a report and a page." : "No file found in the library for this report and page."} />;
  if (error) return <NotFound why={error} />;
  const page = pageSize ?? { w: 1280, h: 720 };
  const hasRegion = s.x !== undefined && s.y !== undefined && !!s.w && !!s.h;
  const region = hasRegion ? { x: s.x!, y: s.y!, w: s.w!, h: s.h! } : { x: 0, y: 0, w: page.w, h: page.h };
  // The part as large as the frame allows, its proportions kept, centred; what is around it is cut off.
  const k = Math.min(viewport.w / region.w, viewport.h / region.h);
  return (
    <div className="flex h-screen w-screen items-center justify-center overflow-hidden">
      <div className="relative shrink-0 overflow-hidden" style={{ width: region.w * k, height: region.h * k }}>
        <div ref={el} className="absolute top-0 left-0 [&_iframe]:border-0" style={{ width: page.w, height: page.h, transform: `scale(${k}) translate(${-region.x}px, ${-region.y}px)`, transformOrigin: "0 0", visibility: found ? "visible" : "hidden" }} />
      </div>
    </div>
  );
}
