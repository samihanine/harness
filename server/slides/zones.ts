/**
 * What a slide needs to know to draw its report view: the size of a picture or of a report page, and the place
 * of a visual on its page (from its link: …/reports/<id>/<page>/<visual>). Used by the app and the PowerPoint.
 */
import { parseLink } from "@shared/links";
import type { Zone, Zones } from "@shared/slides";
import { row, rows } from "../db";
import { resolveReport } from "../pbi/resolve";
import { visualPlaces } from "../capture/browser";
import { pictureOf } from "./render";

/** The size of a PNG, JPEG or SVG. */
function imageSize(b: Uint8Array): { w: number; h: number } | undefined {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (b[0] === 0x89 && b[1] === 0x50) return { w: v.getUint32(16), h: v.getUint32(20) };
  if (b[0] === 0xff && b[1] === 0xd8) {
    for (let i = 2; i + 9 < b.length; ) {
      if (b[i] !== 0xff) i++;
      else if (b[i + 1] >= 0xc0 && b[i + 1] <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(b[i + 1])) return { h: v.getUint16(i + 5), w: v.getUint16(i + 7) };
      else i += 2 + v.getUint16(i + 2);
    }
  }
  const head = new TextDecoder().decode(b.slice(0, 600));
  const box = head.match(/viewBox="[\d.\s-]*?([\d.]+)[\s,]+([\d.]+)"/);
  return box ? { w: Number(box[1]), h: Number(box[2]) } : undefined;
}

/** A link's report pages and visuals, from its rows (the library or a Builder report). */
async function structureOf(url: string, _since = 0) {
  const l = parseLink(url);
  const id = l?.report ?? l?.bare;
  if (!id) throw new Error(`Not a Power BI report link: ${url}`);
  const r = row<{ id: number }>("SELECT id FROM report WHERE pbi_id = ? ORDER BY kind = 'pbix' DESC, id LIMIT 1", id);
  if (!r) throw new Error("This report is not in the library: add it (Library › Reports) to place its views.");
  const pages = rows<{ id: number; name: string; display_name: string; width: number; height: number }>("SELECT id, name, display_name, width, height FROM page WHERE report_id = ? ORDER BY position", r.id).map((p) => ({
    name: p.name,
    displayName: p.display_name,
    size: { width: p.width, height: p.height },
    visuals: rows<{ name: string; title: string | null; x: number; y: number; width: number; height: number }>("SELECT name, title, x, y, width, height FROM visual WHERE page_id = ?", p.id).map((v) => ({ name: v.name, title: v.title ?? undefined, position: { x: v.x, y: v.y, width: v.width, height: v.height } })),
  }));
  return { s: { pages }, link: l! };
}

type Page = { name: string; displayName: string; size?: { width?: number; height?: number }; visuals?: { name: string; title?: string; position?: { x: number; y: number; width: number; height: number } }[] };

/** The size of a link's page and the place of its visual; a page or a visual that is not in the report is an error. */
async function powerbiZone(url: string, since = 0): Promise<{ zone?: Zone; error?: string }> {
  let found: Awaited<ReturnType<typeof structureOf>>;
  try {
    found = await structureOf(url, since);
  } catch (e) {
    return { error: `Could not read the report's pages and visuals: ${e instanceof Error ? e.message : String(e)}` };
  }
  const { s, link } = found;
  const pages = (s.pages ?? []) as Page[];
  const wanted = link.page ? decodeURIComponent(link.page) : undefined;
  const page = wanted ? pages.find((p) => p.name === wanted || p.displayName.toLowerCase() === wanted.toLowerCase()) : pages[0];
  if (!page) return { error: wanted ? `Page "${wanted}" is not in the report (pages: ${pages.map((p) => p.displayName).join(", ")})` : "The report has no page" };
  const w = page.size?.width || 1280;
  const h = page.size?.height || 720;
  if (!link.visual) return { zone: { page: { w, h } } };
  const v = page.visuals?.find((x) => x.name === link.visual) ?? page.visuals?.find((x) => (x.title ?? "").toLowerCase() === decodeURIComponent(link.visual!).toLowerCase());
  const p = v?.position;
  if (!p) return { zone: { page: { w, h } }, error: `Visual "${link.visual}" is not on page "${page.displayName}"` };
  // A visual in a group: its place on the page, as drawn (the structure gives it within its group).
  const at = (await placesOf(url, page.name, since))[v!.name] ?? p;
  return { zone: { page: { w, h }, box: { x: at.x / w, y: at.y / h, w: p.width / w, h: p.height / h } } };
}

/** The visuals of a page that are not where the structure says (grouped ones), read once per page (30 minutes). */
const places = new Map<string, { at: number; value: Promise<Record<string, { x: number; y: number }>> }>();
function placesOf(url: string, page: string, since: number) {
  const l = parseLink(url)!;
  const key = `${l.report ?? l.bare}/${page}`;
  const hit = places.get(key);
  if (hit && Date.now() - hit.at < 30 * 60_000 && hit.at >= since) return hit.value;
  const value = resolveReport({ id: (l.report ?? l.bare)!, groupId: l.groupId, appId: l.appId }).then((r) => visualPlaces({ id: r.id, groupId: r.groupId, appId: r.appId }, page));
  const entry = { at: Date.now(), value };
  places.set(key, entry);
  // Unreadable: the structure's places are kept this time (most visuals are not grouped), read again next time.
  return value.catch(() => (places.get(key) === entry && places.delete(key), {} as Record<string, { x: number; y: number }>));
}

/** Where the grouped visuals of a page are on it (page pixels), as drawn. */
export const visualPlacesOf = (url: string, page: string) => placesOf(url, page, 0);

/** The zones of links and pictures, and why those that cannot be read could not (a slide then says it). */
export async function zonesWithErrors(keys: string[], since = 0): Promise<{ zones: Zones; errors: Record<string, string> }> {
  const zones: Zones = {};
  const errors: Record<string, string> = {};
  await Promise.all(
    [...new Set(keys)].map(async (k) => {
      try {
        if (/^https:\/\/app\.powerbi\.com/i.test(k)) {
          const { zone, error } = await powerbiZone(k, since);
          if (zone) zones[k] = zone;
          if (error) errors[k] = error;
        } else {
          const b = await pictureOf(k);
          const s = b && imageSize(b.data);
          if (s) zones[k] = { page: s };
          else errors[k] = `Picture "${k}" could not be read`;
        }
      } catch (e) {
        errors[k] = e instanceof Error ? e.message : String(e);
      }
    }),
  );
  return { zones, errors };
}

/** The zones of links and pictures (those that cannot be read are left out). */
export async function zonesOf(keys: string[]): Promise<Zones> {
  return (await zonesWithErrors(keys)).zones;
}
