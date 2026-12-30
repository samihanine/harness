/**
 * "See what the user sees" without screen sharing: a headless browser on the server (the Edge or Chrome
 * already installed, else Playwright's Chromium) embeds the same report with the user's token, applies the
 * state of the user's view (a bookmark state captured in the browser: page, filters, slicers) and takes a
 * picture. Works on Power BI Pro (no Export To File API). The browser and the last reports stay open, so
 * a picture takes a few seconds. The same page renders PDF pages to pictures (pdf.js) for the Presenter.
 */
import type { Browser, BrowserContext, Page } from "playwright-core";
import type { Ref } from "@shared/types";
import { accessToken } from "../ms/auth";
import { staticFile } from "../static";
import { matchPlaces, type DrawnVisual } from "../slides/places";

let browser: Promise<Browser> | undefined;
let context: BrowserContext | undefined;

async function launch(): Promise<Browser> {
  const { chromium } = await import("playwright-core");
  const proxy = process.env.HTTPS_PROXY ?? process.env.https_proxy;
  const options = { headless: true, args: ["--no-sandbox", "--disable-dev-shm-usage"], ...(proxy ? { proxy: { server: proxy, bypass: process.env.NO_PROXY ?? "localhost,127.0.0.1" } } : {}) };
  const attempts = [() => chromium.launch(options), () => chromium.launch({ ...options, channel: "msedge" }), () => chromium.launch({ ...options, channel: "chrome" }), () => chromium.launch({ ...options, executablePath: "/opt/pw-browsers/chromium" })];
  let last: unknown;
  for (const attempt of attempts) {
    try {
      return await attempt();
    } catch (e) {
      last = e;
    }
  }
  throw new Error(`No browser to take pictures with (install Edge or Chrome): ${last instanceof Error ? last.message.split("\n")[0] : last}`);
}

/** The one headless browser of the server (launched on first use, kept open). */
export async function sharedBrowser(): Promise<Browser> {
  browser ??= launch().catch((e) => {
    browser = undefined;
    throw e;
  });
  return browser;
}

async function newPage(): Promise<Page> {
  const b = await sharedBrowser();
  // Drawn at twice the resolution: a visual alone is pictured sharp (pages are taken at 1x).
  context ??= await b.newContext({ viewport: { width: 1280, height: 720 }, deviceScaleFactor: 2 });
  return context.newPage();
}

const script = async (path: string) => {
  const f = staticFile(`node_modules/${path}`);
  if (!f) throw new Error(`Missing ${path}`);
  return f.text();
};

/* ------------------------------- Power BI ------------------------------- */

/**
 * One report open in the headless browser. `lock` runs the pictures of a report one at a time (they change its page,
 * its size); `dirty`: a state or filters were applied, the clean view is the one captured at load (`initial`).
 */
type Embedded = { page: Page; ref: Ref; usedAt: number; tokenAt: number; size: string; state?: string; dirty?: boolean; lock: Promise<unknown> };
const reports = new Map<string, Promise<Embedded>>();
const MAX_OPEN = 5;

export const embedUrl = (ref: Ref) => `https://app.powerbi.com/reportEmbed?reportId=${ref.id}${ref.appId ? `&appId=${ref.appId}` : ref.groupId ? `&groupId=${ref.groupId}` : ""}`;

/** Runs `fn` alone on the report (the other pictures and reads of the same report wait). */
function locked<T>(e: Embedded, fn: () => Promise<T>): Promise<T> {
  const run = e.lock.then(fn, fn);
  e.lock = run.catch(() => undefined);
  return run;
}

/** The frame of the report at another size: Power BI lays the page out again, the report is not loaded again. */
async function resize(e: Embedded, width: number, height: number) {
  const size = `${width}x${height}`;
  if (e.size === size) return false;
  await e.page.setViewportSize({ width, height });
  await e.page.evaluate(({ width, height }) => ((document.getElementById("r") as HTMLElement).style.cssText = `width:${width}px;height:${height}px`), { width, height });
  e.size = size;
  return true;
}

/** Waits for Power BI's "rendered" after a change (a new size, a page): at least `min` ms, at most `max`. */
const settle = (e: Embedded, min = 1_000, max = 4_000) =>
  e.page.evaluate(
    ({ min, max }) =>
      new Promise<void>((resolve) => {
        const report = (window as any).report;
        const t0 = Date.now();
        let done = false;
        const finish = () => {
          if (done) return;
          done = true;
          report.off("rendered", finish);
          setTimeout(resolve, Math.max(0, min - (Date.now() - t0)));
        };
        report.on("rendered", finish);
        setTimeout(finish, max);
      }),
    { min, max },
  );

/**
 * Waits until the page no longer changes (15 s at most): a visual queried or laid out again is drawn pale, then for good,
 * after Power BI has said it was rendered.
 */
async function still(e: Embedded, size: { width: number; height: number }) {
  const end = Date.now() + 15_000;
  let before: Buffer | undefined;
  let same = 0;
  await e.page.waitForTimeout(600);
  while (Date.now() < end) {
    const now = await e.page.screenshot({ type: "png", clip: { x: 0, y: 0, ...size }, scale: "css" });
    same = before?.equals(now) ? same + 1 : 0;
    if (same >= 2) return;
    before = now;
    await e.page.waitForTimeout(400);
  }
}

/** A page ready to embed a report (`#r`), of the server's context or of one of its own. */
export async function reportPage(own: BrowserContext | undefined, width: number, height: number): Promise<Page> {
  const page = own ? await own.newPage() : await newPage();
  await page.setViewportSize({ width, height });
  await page.setContent(`<!doctype html><html><body style="margin:0;background:#fff"><div id="r" style="width:${width}px;height:${height}px"></div></body></html>`);
  await page.addScriptTag({ content: await script("powerbi-client/dist/powerbi.min.js") });
  return page;
}

/** Loads the report in the page, until its first page has drawn. */
async function load(page: Page, ref: Ref) {
  const token = await accessToken("powerbi");
  await page.evaluate(
    ({ id, url, token }) =>
      new Promise<void>((resolve, reject) => {
        const pbi = (window as any)["powerbi-client"];
        const service = (window as any).powerbi;
        // Loaded again in the same page: the browser, the scripts and the sign-in are kept.
          service.reset(document.getElementById("r"));
          const report = service.embed(document.getElementById("r"), {
          type: "report",
          id,
          embedUrl: url,
          accessToken: token,
          tokenType: pbi.models.TokenType.Aad,
          permissions: pbi.models.Permissions.Read,
          viewMode: pbi.models.ViewMode.View,
          settings: { visualRenderedEvents: true, panes: { filters: { visible: false }, pageNavigation: { visible: false } }, background: pbi.models.BackgroundType.Default, layoutType: pbi.models.LayoutType.Custom, customLayout: { displayOption: pbi.models.DisplayOption.FitToPage } },
        });
        const w = window as any;
        w.report = report;
        // Which visuals have drawn, and the errors of those that cannot: a picture never waits for them all.
        w.drawn = new Set<string>();
        w.visualErrors = [] as string[];
        report.on("visualRendered", (e: any) => e.detail?.name && w.drawn.add(e.detail.name));
        let finished = false;
        const done = (err?: Error) => {
          if (finished) return;
          finished = true;
          clearTimeout(timer);
          err ? reject(err) : resolve();
        };
        const timer = setTimeout(() => done(new Error("The report did not load in 60 s")), 60_000);
        // Ready when the first page has drawn; once loaded, a visual that never finishes (a slow query) stops the wait after 20 s.
        report.on("rendered", () => done());
        report.on("loaded", async () => {
          setTimeout(() => done(), 20_000);
          // The report as published (its default slicers): the clean view a slide's picture comes back to.
          w.initial = (await report.bookmarksManager.capture().catch(() => undefined))?.state;
        });
        // A visual that cannot draw (a wrong field, no data) does not stop the report: only a failed load does.
        report.on("error", (e: any) => {
          const text = `${e.detail?.message ?? ""} ${e.detail?.detailedMessage ?? ""}`.trim();
          if (/visual|query/i.test(text) && !/LoadReport/i.test(text)) return void w.visualErrors.push(text.slice(0, 300));
          done(new Error(e.detail?.detailedMessage ?? e.detail?.message ?? "Could not load the report"));
        });
      }),
    { id: ref.id, url: embedUrl(ref), token },
  );
}

/**
 * The report embedded in a page of the headless browser (kept open for the next pictures and reads). Asked at
 * another size, the same embed is resized: the report is never loaded twice (that reload made every other picture
 * wait, and failed the reads running meanwhile).
 */
async function embedded(ref: Ref, width?: number, height?: number): Promise<Embedded> {
  const key = ref.id;
  const open = reports.get(key);
  if (open) {
    const e = await open.catch(() => undefined);
    if (e && !e.page.isClosed()) {
      // Its size is set by each picture, under the report's lock.
      e.usedAt = Date.now();
      return e;
    }
    if (reports.get(key) === open) reports.delete(key);
  }
  width ??= 1280;
  height ??= 720;
  const size = `${width}x${height}`;
  const made = (async () => {
    const page = await reportPage(undefined, width, height);
    // The authoring SDK reads the fields of each visual (also in view mode): the structure of view-only reports.
    await page.addScriptTag({ content: await script("powerbi-report-authoring/dist/powerbi-report-authoring.min.js") }).catch(() => undefined);
    await load(page, ref);
    return { page, ref, usedAt: Date.now(), tokenAt: Date.now(), size, lock: Promise.resolve() } satisfies Embedded;
  })();
  reports.set(key, made);
  made.catch(() => reports.get(key) === made && reports.delete(key));
  // The least recently used report closed past a few (once what it is doing is finished).
  if (reports.size > MAX_OPEN) {
    const all = await Promise.all([...reports.entries()].map(async ([k, p]) => [k, await p.catch(() => undefined)] as const));
    const oldest = all.filter(([, e]) => e).sort((a, b) => a[1]!.usedAt - b[1]!.usedAt)[0];
    if (oldest && oldest[0] !== key) {
      reports.delete(oldest[0]);
      const e = oldest[1]!;
      void locked(e, () => e.page.close()).catch(() => undefined);
    }
  }
  return made;
}

/**
 * Runs `fn` on the report open in the headless browser, alone (its lock), with a fresh token. A report closed
 * meanwhile (too many open) is opened again once.
 */
async function withReport<T>(ref: Ref, fn: (e: Embedded) => Promise<T>, size?: { width: number; height: number }): Promise<T> {
  for (let attempt = 0; ; attempt++) {
    const e = await embedded(ref, size?.width, size?.height);
    try {
      return await locked(e, async () => {
        if (e.page.isClosed()) throw new Error("The report's page was closed");
        if (Date.now() - e.tokenAt > 40 * 60_000) {
          const token = await accessToken("powerbi");
          await e.page.evaluate((t) => (window as any).report.setAccessToken(t), token).catch(() => undefined);
          e.tokenAt = Date.now();
        }
        return fn(e);
      });
    } catch (err) {
      if (attempt === 0 && e.page.isClosed()) continue;
      throw err;
    }
  }
}

/** Forgets a report open in the headless browser (it was saved: the next picture loads the new version). */
export async function forgetReport(id: string) {
  const open = reports.get(id);
  reports.delete(id);
  const e = await open?.catch(() => undefined);
  await e?.page.close().catch(() => undefined);
}

/**
 * The report was replaced in Power BI (the same id): loaded again in its open page, ahead of the next picture, which
 * waits only for the rest of that load. Not open yet: opened.
 */
export function reloadReport(ref: Ref) {
  const open = reports.get(ref.id);
  if (!open) return warmReport(ref);
  void (async () => {
    const e = await open.catch(() => undefined);
    if (!e || e.page.isClosed()) return warmReport(ref);
    await locked(e, async () => {
      e.state = undefined;
      e.dirty = false;
      await load(e.page, ref);
      e.usedAt = e.tokenAt = Date.now();
    });
  })().catch(() => forgetReport(ref.id));
}

/** Opens a report in the headless browser ahead of time: the first picture then takes about a second. */
export function warmReport(ref: Ref) {
  void embedded(ref, 1280, 720).catch(() => undefined);
}

export type CaptureOptions = {
  /** The user's view as a bookmark state (page, filters, slicers): what they see. */
  state?: string;
  /** Page name or display name (without state: the report's first page). */
  page?: string;
  /** Filters to apply on the report (Power BI filter objects), e.g. for a deck. */
  filters?: unknown[];
  /** A visual (name or title): only its zone is kept. */
  visual?: string;
  /** A part of the page (fractions of its size): the page is drawn large enough for it to be sharp, only the part is kept. */
  region?: { x: number; y: number; w: number; h: number };
  width?: number;
  height?: number;
};

type ViewOptions = { /** How long a visual still loading is waited for (ms). */ wait?: number; state?: string; keep?: boolean; restore?: boolean; page?: string; filters?: unknown[]; visual?: string };

/**
 * Shows a view on the embedded report: a bookmark state, or a clean view of a page (no filter left from a previous
 * picture; with `restore`, the slicers as published), then filters; waits for its visuals (bounded). What is on the
 * page, and the place of a visual in the frame.
 */
const showView = (e: Embedded, o: ViewOptions) =>
  e.page.evaluate(
    async ({ state, keep, restore, page, filters, visual, wait: patience }) => {
      const report = (window as any).report;
      const w = window as any;
      const rendered = () =>
        new Promise<void>((resolve) => {
          // A new view: what has drawn is counted again.
          w.drawn = new Set<string>();
          w.visualErrors = [];
          const done = () => (report.off("rendered"), resolve());
          report.on("rendered", done);
          // A change that draws nothing new sends no "rendered": not waited for long.
          setTimeout(done, 6_000);
        });
      const pages = await report.getPages();
      let changed = false;
      if (keep) {
        // The view already shown: nothing to apply.
      } else if (state) {
        const wait = rendered();
        await report.bookmarksManager.applyState(state);
        await wait;
        changed = true;
      } else {
        // A clean view: the report as published (its own filters and slicers) if a state or filters changed it, then
        // the page asked (or the first). Its filters are never removed: they are part of the report (scope, format…).
        if (restore) {
          const wait = rendered();
          if (w.initial) await report.bookmarksManager.applyState(w.initial).catch(() => undefined);
          else await report.removeFilters().catch(() => undefined);
          await wait;
          changed = true;
        }
        const now = changed ? await report.getPages() : pages;
        const target = page ? now.find((p: any) => p.name === page || p.displayName.toLowerCase() === String(page).toLowerCase()) : now.find((p: any) => p.isActive) ?? now[0];
        if (page && !target) throw new Error(`No page "${page}". Pages: ${pages.map((p: any) => `"${p.displayName}" (${p.name})`).join(", ")}`);
        const active = now.find((p: any) => p.isActive);
        if (target && (!active || active.name !== target.name)) {
          const wait = rendered();
          await target.setActive();
          await wait;
          changed = true;
        }
      }
      if (filters?.length) {
        const wait = rendered();
        await report.updateFilters(1, filters).catch(async () => report.setFilters(filters));
        await wait;
        changed = true;
      }
      if (!changed) await new Promise((r) => setTimeout(r, 300));
      const current = (await report.getPages()).find((p: any) => p.isActive);
      const visuals = await current.getVisuals();
      // Visuals with data still drawing get a little more time (bounded: a stuck one is reported, not waited for).
      const DECOR = ["shape", "textbox", "image", "actionButton", "basicShape"];
      const shown = visuals.filter((v: any) => v.layout?.displayState?.mode !== 1);
      const pendingOf = () => shown.filter((v: any) => !DECOR.includes(v.type) && !w.drawn?.has(v.name));
      for (let t = 0; pendingOf().length && t < patience; t += 500) await new Promise((r) => setTimeout(r, 500));
      let clip: { x: number; y: number; width: number; height: number } | undefined;
      if (visual) {
        const v = visuals.find((x: any) => x.name === visual) ?? visuals.find((x: any) => (x.title ?? "").toLowerCase() === String(visual).toLowerCase());
        if (!v) throw new Error(`No visual "${visual}" on page "${current.displayName}". Visuals: ${visuals.map((x: any) => `"${x.title ?? x.type}" (${x.name})`).join(", ")}`);
        // The page is drawn fitted to the frame: positions scaled by the page's size.
        const size = current.defaultSize ?? { width: 1280, height: 720 };
        const frame = document.querySelector("#r iframe")!.getBoundingClientRect();
        const k = Math.min(frame.width / size.width, frame.height / size.height);
        const ox = (frame.width - size.width * k) / 2, oy = (frame.height - size.height * k) / 2;
        clip = { x: Math.max(0, ox + v.layout.x * k), y: Math.max(0, oy + v.layout.y * k), width: v.layout.width * k, height: v.layout.height * k };
      }
      return {
        size: (current.defaultSize ?? { width: 1280, height: 720 }) as { width: number; height: number },
        page: { name: current.name, displayName: current.displayName },
        pages: pages.map((p: any) => ({ name: p.name, displayName: p.displayName })),
        visuals: shown.map((v: any) => ({ name: v.name, type: v.type, title: v.title })),
        notDrawn: pendingOf().map((v: any) => ({ name: v.name, type: v.type, title: v.title })),
        errors: [...new Set<string>(w.visualErrors ?? [])],
        changed,
        clip,
      };
    },
    { state: o.state, keep: !!o.keep, restore: !!o.restore, page: o.page, filters: o.filters, visual: o.visual, wait: o.wait ?? 15_000 },
  );

/** A picture of a report page (or of one visual) as the given state shows it, and what is on that page. */
export async function captureReport(ref: Ref, o: CaptureOptions = {}): Promise<{ png: Buffer; page: { name: string; displayName: string }; pages: { name: string; displayName: string }[]; visuals: { name: string; type: string; title?: string }[]; notDrawn: { name: string; type: string; title?: string }[]; errors: string[] }> {
  const width = o.width ?? 1280;
  const height = o.height ?? 720;
  return withReport(
    ref,
    async (e) => {
      const resized = await resize(e, width, height);
      const { changed, clip: visualClip, ...info } = await showView(e, { state: o.state, keep: !!o.state && o.state === e.state, restore: e.dirty && !o.state, page: o.page, filters: o.filters, visual: o.visual });
      if (resized && !changed) await settle(e);
      if (o.state || o.filters?.length) e.dirty = true;
      else if (e.dirty) e.dirty = false;
      // A part of the page: the page is laid out at a size where that part is about 1600 px wide.
      let clip = visualClip;
      if (o.region && !clip) {
        const f = Math.min(1.5, 1600 / (o.region.w * info.size.width));
        const W = Math.round(info.size.width * f);
        const H = Math.round(info.size.height * f);
        if (await resize(e, W, H)) await settle(e, 1_500, 5_000);
        clip = { x: o.region.x * W, y: o.region.y * H, width: o.region.w * W, height: o.region.h * H };
      }
      // The same view again (state already applied): nothing to redraw.
      e.state = o.state && !o.filters?.length ? o.state : undefined;
      // Visuals draw a little after "rendered" (animations).
      await e.page.waitForTimeout(800);
      const png = await e.page.screenshot({ type: "png", clip: clip ?? { x: 0, y: 0, width, height }, scale: clip ? "device" : "css" });
      return { png, ...info };
    },
    { width, height },
  );
}

/** The state (a bookmark) of a page with filters, to open it so elsewhere. */
export async function viewState(ref: Ref, o: { page?: string; filters?: unknown[] }) {
  return withReport(ref, async (e) => {
    await showView(e, { page: o.page, restore: e.dirty, filters: o.filters });
    e.dirty = !!o.filters?.length;
    e.state = undefined;
    return (await e.page.evaluate(async () => (await (window as any).report.bookmarksManager.capture()).state)) as string;
  });
}

/** The frame where a page is drawn whole and sharp: its own proportions, about 1600 px wide (pictured at 2×). */
const pageFrame = (s: { w: number; h: number }) => {
  const f = Math.min(1.6, 1600 / Math.max(1, s.w));
  return { width: Math.round(s.w * f), height: Math.round(s.h * f) };
};

/**
 * A whole report page as published (no state, no filter), drawn in a frame of its own proportions and pictured at
 * twice the resolution: the one picture every slide on this page is cut from (`cropPicture`), so a deck loads each
 * page once. `size`, when known (the report's structure), lays the frame out before the page is shown: it is drawn once.
 */
export async function capturePage(ref: Ref, o: { page?: string; size?: { w: number; h: number }; filters?: unknown[] } = {}) {
  const first = o.size ? pageFrame(o.size) : undefined;
  return withReport(
    ref,
    async (e) => {
      const before = first ? await resize(e, first.width, first.height) : false;
      const { changed, clip: _clip, ...info } = await showView(e, { page: o.page, restore: e.dirty, filters: o.filters, wait: 45_000 });
      e.dirty = !!o.filters?.length;
      e.state = undefined;
      const size = { w: info.size.width, h: info.size.height };
      const frame = pageFrame(size);
      if (await resize(e, frame.width, frame.height)) await settle(e, 1_500, 5_000);
      else if (before && !changed) await settle(e);
      await still(e, frame);
      const png = await e.page.screenshot({ type: "png", clip: { x: 0, y: 0, width: frame.width, height: frame.height }, scale: "device" });
      return { png, size, page: info.page, notDrawn: info.notDrawn, errors: info.errors };
    },
    first,
  );
}

/**
 * Where the visuals of a page really are (page pixels). The embed API gives a grouped visual's position within its
 * group, not on the page: read as is, its zoom and its mark land elsewhere. The page is shown (its layout only: no
 * wait for data) and each visual is found in the report's drawing by its size and its place in its group.
 * Returns only the visuals that are not where the API says.
 */
export async function visualPlaces(ref: Ref, page?: string): Promise<Record<string, { x: number; y: number }>> {
  return withReport(ref, async (e) => {
    const api = await e.page.evaluate(async (page) => {
      const report = (window as any).report;
      const pages = await report.getPages();
      const target = page ? pages.find((p: any) => p.name === page || p.displayName.toLowerCase() === String(page).toLowerCase()) : pages.find((p: any) => p.isActive) ?? pages[0];
      if (!target) throw new Error(`No page "${page}"`);
      if (!target.isActive) {
        await target.setActive();
        // The layout is drawn well before the data: a short wait.
        await new Promise((r) => setTimeout(r, 1_500));
      }
      const size = target.defaultSize ?? { width: 1280, height: 720 };
      const frame = document.querySelector("#r iframe")!.getBoundingClientRect();
      const k = Math.min(frame.width / size.width, frame.height / size.height);
      const visuals = (await target.getVisuals()).filter((v: any) => v.layout?.displayState?.mode !== 1).map((v: any) => ({ name: v.name, x: v.layout.x, y: v.layout.y, w: v.layout.width, h: v.layout.height }));
      return { k, ox: (frame.width - size.width * k) / 2, oy: (frame.height - size.height * k) / 2, visuals };
    }, page);
    const frame = e.page.frames().find((f) => /reportEmbed/i.test(f.url()));
    if (!frame) return {};
    const { k, ox, oy, visuals } = api;
    // A page just opened is drawn little by little: read again until every visual is found (5 seconds at most).
    const end = Date.now() + 5_000;
    for (;;) {
      const drawn: DrawnVisual[] = await frame.evaluate(() =>
        [...document.querySelectorAll("visual-container")].flatMap((host) => {
          const inner = (host.querySelector(".visualContainer") ?? host.firstElementChild) as HTMLElement | null;
          if (!inner) return [];
          const r = inner.getBoundingClientRect();
          const h = host.getBoundingClientRect();
          return r.width > 0 && r.height > 0 ? [{ x: r.x, y: r.y, w: r.width, h: r.height, hx: h.x, hy: h.y }] : [];
        }),
      );
      const found = matchPlaces(visuals, drawn.map((d) => ({ x: (d.x - ox) / k, y: (d.y - oy) / k, w: d.w / k, h: d.h / k, hx: (d.hx - ox) / k, hy: (d.hy - oy) / k })));
      if (!found.missing || Date.now() > end) return found.moved;
      await e.page.waitForTimeout(400);
    }
  });
}

/** A part of a picture (fractions of its size: x, y, w, h), as a PNG. */
export async function cropPicture(png: Uint8Array, r: { x: number; y: number; w: number; h: number }): Promise<Buffer> {
  const page = await newPage();
  try {
    await page.setContent("<!doctype html><html><body></body></html>");
    const out: string = await page.evaluate(
      async ({ data, r }) => {
        const img = new Image();
        img.src = `data:image/png;base64,${data}`;
        await img.decode();
        const W = img.naturalWidth, H = img.naturalHeight;
        const x = Math.max(0, Math.round(r.x * W)), y = Math.max(0, Math.round(r.y * H));
        const w = Math.max(1, Math.min(W - x, Math.round(r.w * W))), h = Math.max(1, Math.min(H - y, Math.round(r.h * H)));
        const c = Object.assign(document.createElement("canvas"), { width: w, height: h });
        c.getContext("2d")!.drawImage(img, x, y, w, h, 0, 0, w, h);
        return c.toDataURL("image/png").split(",")[1];
      },
      { data: Buffer.from(png).toString("base64"), r },
    );
    return Buffer.from(out, "base64");
  } finally {
    await page.close().catch(() => undefined);
  }
}

/** What a hidden embed shows of a report the API cannot read (view only, sensitivity label): pages, visuals, fields, filters. */
export async function embeddedStructure(ref: Ref) {
  const e = await embedded(ref, 1280, 720);
  return e.page.evaluate(async () => {
    const report = (window as any).report;
    const field = (t: any) => (!t ? "?" : t.measure ? `${t.table}[${t.measure}]` : `${t.aggregationFunction ? `${t.aggregationFunction}(` : ""}${t.table}[${t.column ?? t.hierarchyLevel ?? t.hierarchy}]${t.aggregationFunction ? ")" : ""}`);
    const filterOf = (f: any) => {
      const targets = Array.isArray(f.target) ? f.target : [f.target];
      const what = f.values?.length ? `${f.operator ?? "In"} ${JSON.stringify(f.values).slice(0, 300)}` : f.conditions?.length ? f.conditions.map((c: any) => `${c.operator} ${JSON.stringify(c.value ?? "")}`).join(` ${f.logicalOperator ?? "And"} `) : f.hierarchyData ? "hierarchy selection" : f.operator === "All" || !f.values ? "all" : "";
      return { field: targets.map(field).join(" > "), type: f.filterType === 1 ? "basic" : f.filterType === 0 ? "advanced" : f.filterType === 9 ? "hierarchy" : f.filterType === 5 ? "topN" : String(f.filterType ?? ""), ...(what ? { selection: what } : {}), model: f };
    };
    const pages = await report.getPages();
    const out: any[] = [];
    for (const p of pages) {
      const visuals = await p.getVisuals().catch(() => []);
      const filters = await p.getFilters().catch(() => []);
      out.push({
        name: p.name,
        displayName: p.displayName,
        hidden: p.visibility === 1,
        size: p.defaultSize,
        filters: filters.map(filterOf),
        visuals: await Promise.all(
          visuals.map(async (v: any) => {
            const slicer = v.type === "slicer" || v.type === "advancedSlicerVisual" ? await v.getSlicerState().catch(() => null) : null;
            const vf = await v.getFilters().catch(() => []);
            // Fields by role (the authoring SDK; absent on custom visuals).
            const fields: Record<string, string[]> = {};
            const caps = typeof v.getCapabilities === "function" ? await v.getCapabilities().catch(() => null) : null;
            for (const role of caps?.dataRoles ?? []) {
              const f = await v.getDataFields(role.name).catch(() => []);
              if (f.length) fields[role.name] = f.map(field);
            }
            return {
              name: v.name,
              type: v.type,
              title: v.title,
              position: { x: Math.round(v.layout.x), y: Math.round(v.layout.y), width: Math.round(v.layout.width), height: Math.round(v.layout.height) },
              ...(v.layout.displayState?.mode === 1 ? { hidden: true } : {}),
              ...(Object.keys(fields).length ? { fields } : {}),
              ...(slicer ? { slicerOn: (slicer.targets ?? []).map(field), ...(slicer.filters?.length ? { selected: slicer.filters.map(filterOf) } : {}) } : {}),
              ...(vf.length ? { filters: vf.map(filterOf) } : {}),
            };
          }),
        ),
      });
    }
    const filters = await report.getFilters().catch(() => []);
    return { pages: out, reportFilters: filters.map(filterOf) };
  });
}

/** The data of each table / matrix visual of a report read through an embed (exportData): used to read a documentation report whose model the API cannot query. */
export async function embeddedTables(ref: Ref, max = 5000) {
  const e = await embedded(ref, 1280, 720);
  return e.page.evaluate(async (limit: number) => {
    const report = (window as any).report;
    const out: { page: string; pageName: string; visual: string; type: string; title?: string; csv?: string; error?: string }[] = [];
    for (const p of await report.getPages()) {
      const visuals = await p.getVisuals().catch(() => []);
      for (const v of visuals) {
        if (!["tableEx", "pivotTable", "table", "matrix"].includes(v.type)) continue;
        try {
          const r = await v.exportData(1, limit);
          out.push({ page: p.displayName, pageName: p.name, visual: v.name, type: v.type, title: v.title, csv: r.data });
        } catch (err: any) {
          out.push({ page: p.displayName, pageName: p.name, visual: v.name, type: v.type, title: v.title, error: String(err?.message ?? JSON.stringify(err)).slice(0, 200) });
        }
      }
    }
    return out;
  }, max);
}

/* ---------------------------------- PDF ---------------------------------- */

/** Pictures of a PDF's pages (all, or those asked: 1-based), `width` px wide. */
export async function renderPdf(pdf: Uint8Array, pages?: number[], width = 1280): Promise<Buffer[]> {
  const page = await newPage();
  try {
    await page.setContent("<!doctype html><html><body></body></html>");
    const [lib, worker] = await Promise.all([script("pdfjs-dist/build/pdf.min.mjs"), script("pdfjs-dist/build/pdf.worker.min.mjs")]);
    const images: string[] = await page.evaluate(
      async ({ lib, worker, data, pages, width }) => {
        const url = (code: string) => URL.createObjectURL(new Blob([code], { type: "text/javascript" }));
        const pdfjs = await import(url(lib));
        pdfjs.GlobalWorkerOptions.workerSrc = url(worker);
        const doc = await pdfjs.getDocument({ data: Uint8Array.from(atob(data), (c) => c.charCodeAt(0)) }).promise;
        const wanted = pages?.length ? pages : Array.from({ length: doc.numPages }, (_, i) => i + 1);
        const out: string[] = [];
        for (const n of wanted) {
          if (n < 1 || n > doc.numPages) continue;
          const p = await doc.getPage(n);
          const base = p.getViewport({ scale: 1 });
          const viewport = p.getViewport({ scale: width / base.width });
          const canvas = document.createElement("canvas");
          canvas.width = Math.round(viewport.width);
          canvas.height = Math.round(viewport.height);
          await p.render({ canvas, canvasContext: canvas.getContext("2d")!, viewport }).promise;
          out.push(canvas.toDataURL("image/png").split(",")[1]);
        }
        return out;
      },
      { lib, worker, data: Buffer.from(pdf).toString("base64"), pages, width },
    );
    return images.map((b) => Buffer.from(b, "base64"));
  } finally {
    await page.close().catch(() => undefined);
  }
}

/** An HTML document printed as a PDF (page size given, backgrounds kept). */
export async function renderPdfOf(html: string, size: { width: string; height: string }): Promise<Buffer> {
  const page = await newPage();
  try {
    await page.setContent(html, { waitUntil: "load" });
    return await page.pdf({ width: size.width, height: size.height, printBackground: true, margin: { top: "0", right: "0", bottom: "0", left: "0" } });
  } finally {
    await page.close().catch(() => undefined);
  }
}

/** A picture of an HTML page (`width` px wide, as tall as its content up to `maxHeight`). */
export async function renderHtml(html: string, width = 1280, maxHeight = 2400, tight = false): Promise<Buffer> {
  const page = await newPage();
  try {
    await page.setViewportSize({ width, height: 800 });
    await page.setContent(html, { waitUntil: "load" });
    if (tight) {
      // Cropped to the content itself: no empty space right or below.
      const box = await page.evaluate(() => {
        const r = document.body.firstElementChild!.getBoundingClientRect();
        return { x: 0, y: 0, width: Math.ceil(r.right), height: Math.ceil(r.bottom) };
      });
      return await page.screenshot({ type: "png", clip: { ...box, height: Math.min(maxHeight, box.height) }, scale: "css", fullPage: true });
    }
    const height = Math.min(maxHeight, await page.evaluate(() => document.documentElement.scrollHeight));
    const w = Math.min(width, await page.evaluate(() => document.documentElement.scrollWidth));
    return await page.screenshot({ type: "png", clip: { x: 0, y: 0, width: Math.max(200, w), height: Math.max(100, height) }, scale: "css" });
  } finally {
    await page.close().catch(() => undefined);
  }
}

/** A picture PowerPoint cannot take (SVG, WebP, AVIF…) drawn as a PNG (`width` px wide at most). */
export async function rasterize(bytes: Uint8Array, mime: string, width = 1200): Promise<Buffer> {
  const page = await newPage();
  try {
    await page.setContent("<!doctype html><html><body></body></html>");
    const png: string = await page.evaluate(
      async ({ data, mime, width }) => {
        const img = new Image();
        img.src = `data:${mime};base64,${data}`;
        await img.decode();
        const w0 = img.naturalWidth || 600, h0 = img.naturalHeight || 600;
        const k = Math.min(1, width / w0) * (w0 < 300 ? 300 / w0 : 1);
        const c = Object.assign(document.createElement("canvas"), { width: Math.round(w0 * k), height: Math.round(h0 * k) });
        c.getContext("2d")!.drawImage(img, 0, 0, c.width, c.height);
        return c.toDataURL("image/png").split(",")[1];
      },
      { data: Buffer.from(bytes).toString("base64"), mime, width },
    );
    return Buffer.from(png, "base64");
  } finally {
    await page.close().catch(() => undefined);
  }
}

/** A few frames of a GIF (evenly spread) as PNG, drawn by the browser's own decoder; the first picture only when it has none. */
export async function gifFrames(bytes: Uint8Array, count = 4, width = 800): Promise<Buffer[]> {
  const page = await newPage();
  try {
    await page.setContent("<!doctype html><html><body></body></html>");
    const frames: string[] = await page.evaluate(
      async ({ data, count, width }) => {
        const Decoder = (globalThis as unknown as { ImageDecoder?: new (init: { data: Uint8Array; type: string }) => any }).ImageDecoder;
        if (!Decoder) return [];
        const decoder = new Decoder({ data: Uint8Array.from(atob(data), (c) => c.charCodeAt(0)), type: "image/gif" });
        await decoder.tracks.ready;
        const total: number = decoder.tracks.selectedTrack.frameCount;
        const wanted = total <= count ? Array.from({ length: total }, (_, i) => i) : Array.from({ length: count }, (_, i) => Math.round((i * (total - 1)) / (count - 1)));
        const out: string[] = [];
        for (const frameIndex of wanted) {
          const { image } = await decoder.decode({ frameIndex });
          const k = Math.min(1, width / image.displayWidth);
          const c = Object.assign(document.createElement("canvas"), { width: Math.round(image.displayWidth * k), height: Math.round(image.displayHeight * k) });
          c.getContext("2d")!.drawImage(image, 0, 0, c.width, c.height);
          image.close();
          out.push(c.toDataURL("image/png").split(",")[1]);
        }
        return out;
      },
      { data: Buffer.from(bytes).toString("base64"), count, width },
    );
    if (frames.length) return frames.map((f) => Buffer.from(f, "base64"));
  } finally {
    await page.close().catch(() => undefined);
  }
  return [await rasterize(bytes, "image/gif", width)];
}

/** Closes the headless browser (server stop). */
export async function closeBrowser() {
  const b = await browser?.catch(() => undefined);
  await b?.close().catch(() => undefined);
}
