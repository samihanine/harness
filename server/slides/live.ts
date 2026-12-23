/**
 * Power BI views kept alive in the PowerPoint: Microsoft's Power BI add-in (the one of Insert › Power BI) written into
 * the file, already set on its report page or visual, its own bar folded. The add-in shows one page or one visual —
 * never a group. A part of a page is the page itself, large enough for that part to fill its place, the rest off the slide or
 * under masks (render.ts, "zone": what the app and the pictures show, slicers included); or one add-in per visual, each at
 * its place over the picture of the part ("visuals", Settings › Power BI).
 * Where the add-in cannot run (no Power BI, an old PowerPoint), the picture under it stays.
 */
import { createHash, randomUUID } from "node:crypto";
import { gunzipSync, gzipSync } from "node:zlib";
import JSZip from "jszip";
import { filtersOf, parseLink, pbiFilters, reportUrl } from "@shared/links";
import { pageLink, type Box } from "@shared/slides";
import { row, rows } from "../db";
import { viewState } from "../capture/browser";
import { pbi } from "../ms/api";
import { accessToken } from "../ms/auth";
import { resolveReport } from "../pbi/resolve";
import { onPage } from "./places";
import { visualPlacesOf } from "./zones";

/**
 * What the add-in keeps for itself around the page it shows (inches; read on a real slide): the closed Filters pane on
 * its right, its folded bar at the bottom. Its frame is that much larger, so that the page itself falls where it must.
 */
export const CHROME = { right: 0.36, bottom: 0.25 };

/** Microsoft advises 25 add-ins at most in a presentation; past a few on one view, the picture reads better. */
export const MAX_LIVE = 25;
const MAX_PER_VIEW = 8;

/** One add-in: what it shows, and where in the view (fractions of the view's box). */
export type LiveView = { at: Box; /** Its place on the page, for its picture (absent: the whole page). */ region?: Box; properties: Record<string, unknown>; /** How much larger than its picture its frame is (inches). */ grow?: { w: number; h: number } };

const STILL = new Set(["group", "textbox", "shape", "basicShape", "image", "actionButton", "slicer", "advancedSlicerVisual", "listSlicer", "textSlicer", "pageNavigator", "bookmarkNavigator"]);

const tenant = async () => {
  try {
    return JSON.parse(Buffer.from((await accessToken("powerbi")).split(".")[1], "base64url").toString()).tid as string;
  } catch {
    return undefined;
  }
};

/** The `config` parameter of an embed address when it is one (base64 JSON: the cluster the report is on). */
const configOf = (url?: string) => {
  try {
    const config = new URL(url!).searchParams.get("config");
    return config && JSON.parse(Buffer.from(config, "base64").toString()).clusterUrl ? config : undefined;
  } catch {
    return undefined;
  }
};
/**
 * The add-in reads `config` in the embed address and fails without it ("Unexpected token … is not valid JSON"). From the
 * report itself, else (a report the API cannot read) from any report of the user: the cluster is the organization's.
 */
async function embedConfig(embedUrl?: string) {
  const own = configOf(embedUrl);
  if (own) return own;
  const { value } = await pbi<{ value?: { embedUrl?: string }[] }>("/reports").catch(() => ({ value: [] }));
  return value?.map((r) => configOf(r.embedUrl)).find(Boolean);
}

/**
 * A report state (a bookmark: base64 of gzipped JSON) with its Filters pane hidden; undefined when it is not one that
 * can be read.
 */
export function withoutFilterPane(state: string): string | undefined {
  try {
    const j = JSON.parse(Buffer.from(gunzipSync(Buffer.from(state, "base64"))).toString("utf8"));
    const s = j.explorationState ?? j;
    if (!s || typeof s !== "object" || !("sections" in s || "activeSection" in s)) return undefined;
    const no = { expr: { Literal: { Value: "false" } } };
    s.objects = { ...s.objects, merge: { ...s.objects?.merge, outspacePane: [{ properties: { visible: no, expanded: no } }] } };
    return gzipSync(Buffer.from(JSON.stringify(j))).toString("base64");
  } catch {
    return undefined;
  }
}

/** The add-in of a whole page (its link; a visual's gives its page), undefined when only a picture is possible. */
export const livePage = async (url: string) => (await liveViews(pageLink(url)))[0];

/** The add-ins of a slide's view: its page, or the visuals inside `region`. Empty: only a picture is possible. */
export async function liveViews(url: string, region?: Box): Promise<LiveView[]> {
  const link = parseLink(url);
  const id = link?.report ?? link?.bare;
  if (!link || !id) return [];
  const ref = await resolveReport({ id, groupId: link.groupId, appId: link.appId });
  const config = await embedConfig(ref.embedUrl);
  if (!config) return [];
  const known = row<{ id: number; name: string; pbi_dataset_id: string | null }>("SELECT id, name, pbi_dataset_id FROM report WHERE pbi_id = ? ORDER BY kind = 'pbix' DESC, id LIMIT 1", ref.id);
  const pages = known ? rows<{ id: number; name: string; display_name: string; width: number; height: number }>("SELECT id, name, display_name, width, height FROM page WHERE report_id = ? ORDER BY position", known.id) : [];
  const wanted = link.page && decodeURIComponent(link.page);
  const page = wanted ? pages.find((p) => p.name === wanted || p.display_name.toLowerCase() === wanted.toLowerCase()) : pages[0];
  const pageName = page?.name ?? wanted;
  const filters = pbiFilters(filtersOf(url));
  const state = filters.length ? await viewState(ref, { page: pageName, filters }) : undefined;
  const ctid = await tenant();
  const properties = (visual?: { name: string; title: string | null }) => {
    const query = new URLSearchParams({ ...(ctid && { ctid }), ...(visual && { pbi_source: "shareVisual", visual: visual.name }) }).toString();
    return {
      reportUrl: `${reportUrl(ref)}${pageName ? `/${encodeURIComponent(pageName)}` : ""}${query ? `?${query}` : ""}`,
      reportName: known?.name ?? "Power BI",
      reportState: "CONNECTED",
      embedUrl: `/reportEmbed?${new URLSearchParams({ reportId: ref.id, ...(ref.appId ? { appId: ref.appId } : ref.groupId ? { groupId: ref.groupId } : {}), config, ...(ctid && { ctid }), disableSensitivityBanner: "true" })}`,
      ...(known?.pbi_dataset_id && { datasetId: known.pbi_dataset_id }),
      ...(pageName && { pageName }),
      ...(page && { pageDisplayName: page.display_name }),
      ...(visual && { visualName: visual.name, artifactName: visual.title ?? undefined }),
      ...(state && { bookmark: state, initialStateBookmark: state }),
      backgroundColor: "#FFFFFF",
      // As little of the add-in's own interface as it allows.
      isFooterCollapsed: true,
      isFiltersActionButtonVisible: false,
      isVisualContainerHeaderHidden: true,
      artifactViewState: "live",
      reportEmbeddedTime: new Date().toISOString(),
    };
  };
  const whole = !region || (region.x <= 0.002 && region.y <= 0.002 && region.w >= 0.996 && region.h >= 0.996);
  if (whole && !link.visual) return [{ at: { x: 0, y: 0, w: 1, h: 1 }, properties: properties() }];
  if (!page) return [];
  const visuals = rows<{ name: string; type: string; title: string | null; x: number; y: number; width: number; height: number; group_name: string | null }>("SELECT name, type, title, x, y, width, height, group_name FROM visual WHERE page_id = ? AND hidden = 0", page.id);
  if (!region) {
    // A visual's own link that the structure does not place: it fills the view.
    const v = visuals.find((x) => x.name === link.visual);
    return v ? [{ at: { x: 0, y: 0, w: 1, h: 1 }, properties: properties(v) }] : [];
  }
  // (A visual's link shows that visual only, whatever lies over it.)
  const places = await visualPlacesOf(url, page.name);
  const inside = visuals.filter((v) => (link.visual ? v.name === link.visual : !STILL.has(v.type))).flatMap((v) => {
    const at = places[v.name] ?? onPage(v, visuals);
    const box = { x: at.x / page.width, y: at.y / page.height, w: v.width / page.width, h: v.height / page.height };
    // Entirely in the part shown (a hair over its edge is fine): a visual cut by the edge stays a picture.
    const seen = Math.max(0, Math.min(box.x + box.w, region.x + region.w) - Math.max(box.x, region.x)) * Math.max(0, Math.min(box.y + box.h, region.y + region.h) - Math.max(box.y, region.y));
    return box.w > 0 && box.h > 0 && seen >= 0.95 * box.w * box.h ? [{ v, box }] : [];
  });
  if (inside.length > MAX_PER_VIEW) return [];
  return inside.map(({ v, box }) => ({ region: box, at: { x: (box.x - region.x) / region.w, y: (box.y - region.y) / region.h, w: box.w / region.w, h: box.h / region.h }, properties: properties(v) }));
}

const xml = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
const WE = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const extension = (properties: Record<string, unknown>) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<we:webextension xmlns:we="${WE}" id="{${randomUUID().toUpperCase()}}"><we:reference id="wa200003233" version="2.0.0.3" store="en-US" storeType="OMEX"/><we:alternateReferences><we:reference id="WA200003233" version="2.0.0.3" store="WA200003233" storeType="OMEX"/></we:alternateReferences><we:properties>${Object.entries(properties).filter(([, v]) => v !== undefined).map(([k, v]) => `<we:property name="${k}" value="${xml(JSON.stringify(v))}"/>`).join("")}</we:properties><we:bindings/><we:snapshot xmlns:r="${REL}" r:embed="rId1"/></we:webextension>`;

/** The name of the picture an add-in replaces (server/slides/render.ts names it so). */
export const liveName = (n: number) => `Power BI live ${n}`;

/** The same picture on several slides (a report page) kept once in the file. */
async function shareMedia(zip: JSZip) {
  const first = new Map<string, string>();
  const same = new Map<string, string>();
  for (const path of Object.keys(zip.files).filter((p) => /^ppt\/media\/[^/]+$/.test(p) && !zip.files[p].dir)) {
    const hash = `${path.split(".").pop()}:${createHash("sha256").update(await zip.file(path)!.async("nodebuffer")).digest("hex")}`;
    const known = first.get(hash);
    if (known) same.set(path.split("/").pop()!, known.split("/").pop()!), zip.remove(path);
    else first.set(hash, path);
  }
  if (!same.size) return;
  for (const path of Object.keys(zip.files).filter((p) => p.endsWith(".rels")))
    zip.file(path, (await zip.file(path)!.async("string")).replace(/(\/media\/)([^"/]+)"/g, (all, dir, name) => (same.has(name) ? `${dir}${same.get(name)}"` : all)));
}

/** Puts the add-ins in the PowerPoint: each takes the place of its picture, which becomes what it shows until it loads. */
export async function withLive(pptx: Uint8Array, live: LiveView[]): Promise<Buffer> {
  if (!live.length) return Buffer.from(pptx);
  const zip = await JSZip.loadAsync(pptx);
  for (const path of Object.keys(zip.files).filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))) {
    let slide = await zip.file(path)!.async("string");
    const relsPath = path.replace("slides/", "slides/_rels/") + ".rels";
    let rels = await zip.file(relsPath)!.async("string");
    let changed = false;
    slide = slide.replace(/<p:pic>[\s\S]*?<\/p:pic>/g, (pic) => {
      const n = Number(pic.match(/<p:cNvPr [^>]*name="Power BI live (\d+)"/)?.[1] ?? -1);
      const id = pic.match(/<p:cNvPr id="(\d+)"/)?.[1];
      const media = pic.match(/r:embed="([^"]+)"/)?.[1];
      const image = rels.match(new RegExp(`<Relationship [^>]*Id="${media}"[^>]*>`))?.[0].match(/Target="([^"]+)"/)?.[1];
      const off = pic.match(/<a:off [^>]*\/>/)?.[0];
      const grow = live[n]?.grow;
      const ext = pic.match(/<a:ext c[^>]*\/>/)?.[0]?.replace(/c([xy])="(\d+)"/g, (_, a, v) => `c${a}="${Number(v) + Math.round((a === "x" ? (grow?.w ?? 0) : (grow?.h ?? 0)) * 914400)}"`);
      if (!live[n] || !id || !image || !off || !ext) return pic;
      changed = true;
      const part = `webextension${n + 1}.xml`;
      zip.file(`ppt/webextensions/${part}`, extension(live[n].properties));
      zip.file(`ppt/webextensions/_rels/${part}.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/image" Target="${image}"/></Relationships>`);
      rels = rels.replace("</Relationships>", `<Relationship Id="rIdLive${n}" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="../webextensions/${part}"/></Relationships>`);
      return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:we="${WE}" xmlns:pca="http://schemas.microsoft.com/office/powerpoint/2013/contentapp" Requires="we pca"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${liveName(n)}" title="Microsoft Power BI"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${off}${ext}</p:xfrm><a:graphic><a:graphicData uri="${WE}"><we:webextensionref r:id="rIdLive${n}"/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback>${pic}</mc:Fallback></mc:AlternateContent>`;
    });
    if (changed) (zip.file(path, slide), zip.file(relsPath, rels));
  }
  await shareMedia(zip);
  const types = "[Content_Types].xml";
  const parts = Object.keys(zip.files).filter((p) => /^ppt\/webextensions\/[^/]+\.xml$/.test(p));
  zip.file(types, (await zip.file(types)!.async("string")).replace("</Types>", `${parts.map((p) => `<Override PartName="/${p}" ContentType="application/vnd.ms-office.webextension+xml"/>`).join("")}</Types>`));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
