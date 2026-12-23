/**
 * Resources: SharePoint / OneDrive documents given by their link (Graph `/shares`), or Confluence pages (type
 * `confluence`, the page id in `item_id`, its title as name), read as markdown and kept whole in `resource.markdown`.
 * A folder's link adds each of its files (direct children; pages of a site are not documents). "Refresh" reads them
 * again when they changed.
 */
import { graph, request } from "../ms/api";
import { confluenceVersion, isConfluenceLink, readConfluencePage } from "./confluence";
import { currentUserId, row, rows, run, sqlite } from "../db";
import { READABLE, toMarkdown } from "./markdown";

export type DriveItem = { id: string; name: string; webUrl: string; size?: number; lastModifiedDateTime?: string; file?: { mimeType?: string }; folder?: { childCount: number }; parentReference?: { driveId: string } };

/** Graph's share id of a link (`u!` + base64url). */
const shareId = (url: string) => `u!${Buffer.from(url.trim()).toString("base64").replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-")}`;

/**
 * The addresses to ask Graph for, from what people copy: a sharing link as it is; the browser's address of a library
 * (…/Forms/AllItems.aspx?id=/sites/…, onedrive.aspx?id=/personal/…) is a page whose `id` is the file; a Teams file link
 * holds the file's address.
 */
export function shareLinks(link: string): string[] {
  let u: URL;
  try {
    u = new URL(link.trim());
  } catch {
    return [link.trim()];
  }
  const inside = u.hostname === "teams.microsoft.com" ? u.searchParams.get("objectUrl") : undefined;
  if (inside && /^https:/i.test(inside)) return shareLinks(inside);
  const id = /\.aspx$/i.test(u.pathname) ? u.searchParams.get("id") : undefined;
  return [...(id?.startsWith("/") ? [`${u.origin}${id.split("/").map(encodeURIComponent).join("/")}`] : []), u.toString()];
}

/** The file or folder behind a link, with the user's own access. */
export async function itemOf(url: string): Promise<DriveItem> {
  let last: unknown;
  for (const link of shareLinks(url)) {
    try {
      return await graph<DriveItem>(`/shares/${shareId(link)}/driveItem`);
    } catch (e) {
      last = e;
    }
  }
  throw new Error(`This link cannot be opened with your Microsoft account (${last instanceof Error ? last.message : last}). Give the link of a SharePoint or OneDrive file or folder.`);
}

/** What a folder holds (its direct children). */
export async function childrenOf(driveId: string, itemId: string): Promise<DriveItem[]> {
  const children: DriveItem[] = [];
  for (let next: string | undefined = `/drives/${driveId}/items/${itemId}/children?$top=200`; next; ) {
    const page: { value: DriveItem[]; "@odata.nextLink"?: string } = await graph(next);
    children.push(...page.value);
    next = page["@odata.nextLink"];
  }
  return children;
}

export async function contentOf(driveId: string, itemId: string) {
  const r = await request("graph", `/drives/${driveId}/items/${itemId}/content`);
  if (!r.ok) throw new Error(`The file could not be downloaded (${r.status})`);
  return new Uint8Array(await r.arrayBuffer());
}

/** Reads one file into its row (markdown, size, date); the error is kept on the row when it cannot be read. */
async function readInto(id: number, item: DriveItem) {
  const driveId = item.parentReference?.driveId;
  try {
    if (!driveId) throw new Error("No drive");
    if (!READABLE.test(item.name)) throw new Error("This kind of file is not read (pdf, Word, Excel, CSV, PowerPoint, text, markdown, HTML, JSON are).");
    const md = await toMarkdown(item.name, await contentOf(driveId, item.id));
    run("UPDATE resource SET markdown = ?, characters = ?, modified_at = ?, last_refresh = CURRENT_TIMESTAMP, error = NULL, drive_id = ?, item_id = ? WHERE id = ?", md, md.length, item.lastModifiedDateTime ?? null, driveId, item.id, id);
  } catch (e) {
    run("UPDATE resource SET error = ?, last_refresh = CURRENT_TIMESTAMP, drive_id = ?, item_id = ? WHERE id = ?", e instanceof Error ? e.message : String(e), driveId ?? null, item.id, id);
  }
}

const typeOf = (name: string) => name.split(".").pop()?.toLowerCase() ?? null;

/** Adds a document, or each file of a folder: returns the new rows' ids. */
export async function addResource(url: string, o: { description?: string; public?: boolean } = {}): Promise<number[]> {
  if (await isConfluenceLink(url)) return [await addConfluencePage(url, o)];
  const item = await itemOf(url);
  const insert = (i: DriveItem, folder?: string) =>
    sqlite
      .query<{ id: number }, any[]>("INSERT INTO resource (name, type, description, url, folder_url, drive_id, item_id, owner_id, public) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id")
      .get(i.name, typeOf(i.name), o.description ?? null, i.webUrl, folder ?? null, i.parentReference?.driveId ?? null, i.id, currentUserId(), o.public === false ? 0 : 1)!.id;
  if (!item.folder) {
    if (/\.aspx$/i.test(item.name)) throw new Error("SharePoint pages (.aspx) are not taken: give the link of a document or of a folder.");
    const known = row<{ id: number }>("SELECT id FROM resource WHERE item_id = ? AND (public = 1 OR owner_id = ?)", item.id, currentUserId());
    if (known) return [known.id];
    const id = insert(item);
    await readInto(id, item);
    return [id];
  }
  const driveId = item.parentReference?.driveId;
  const children = await childrenOf(driveId!, item.id);
  const ids: number[] = [];
  for (const c of children.filter((x) => x.file && !/\.aspx$/i.test(x.name))) {
    if (row("SELECT 1 FROM resource WHERE item_id = ? AND (public = 1 OR owner_id = ?)", c.id, currentUserId())) continue;
    const id = insert({ ...c, parentReference: { driveId: driveId! } }, item.webUrl);
    ids.push(id);
  }
  // Read side by side, a few at a time.
  const queue = [...ids];
  await Promise.all(Array.from({ length: 4 }, async () => {
    for (let id = queue.shift(); id; id = queue.shift()) {
      const r = row<{ drive_id: string; item_id: string; name: string }>("SELECT drive_id, item_id, name FROM resource WHERE id = ?", id)!;
      const c = children.find((x) => x.id === r.item_id)!;
      await readInto(id, { ...c, parentReference: { driveId: r.drive_id } });
    }
  }));
  return ids;
}

/** A Confluence page as a document: read at once (an unreadable page is refused, nothing is added). */
async function addConfluencePage(url: string, o: { description?: string; public?: boolean }) {
  const page = await readConfluencePage(url);
  const known = row<{ id: number }>("SELECT id FROM resource WHERE type = 'confluence' AND item_id = ? AND (public = 1 OR owner_id = ?)", page.id, currentUserId());
  if (known) return known.id;
  return sqlite
    .query<{ id: number }, any[]>("INSERT INTO resource (name, type, description, url, item_id, markdown, characters, modified_at, last_refresh, owner_id, public) VALUES (?, 'confluence', ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP, ?, ?) RETURNING id")
    .get(page.title, o.description ?? null, page.webUrl, page.id, page.markdown, page.markdown.length, page.when ?? String(page.version), currentUserId(), o.public === false ? 0 : 1)!.id;
}

/** Reads a resource again when its file changed (or always with `force`). */
export async function refreshResource(id: number, force = false) {
  const c = row<{ type: string | null; item_id: string | null; url: string; modified_at: string | null }>("SELECT type, item_id, url, modified_at FROM resource WHERE id = ?", id);
  if (c?.type === "confluence") {
    try {
      if (!force && c.item_id && (await confluenceVersion(c.item_id)).when === c.modified_at) return run("UPDATE resource SET last_refresh = CURRENT_TIMESTAMP WHERE id = ?", id);
      const page = await readConfluencePage(c.url, c.item_id ?? undefined);
      return run("UPDATE resource SET name = ?, markdown = ?, characters = ?, modified_at = ?, last_refresh = CURRENT_TIMESTAMP, error = NULL WHERE id = ?", page.title, page.markdown, page.markdown.length, page.when ?? String(page.version), id);
    } catch (e) {
      return run("UPDATE resource SET error = ?, last_refresh = CURRENT_TIMESTAMP WHERE id = ?", e instanceof Error ? e.message : String(e), id);
    }
  }
  const r = row<{ drive_id: string | null; item_id: string | null; url: string; modified_at: string | null; markdown: string | null }>("SELECT drive_id, item_id, url, modified_at, markdown FROM resource WHERE id = ?", id);
  if (!r) throw new Error(`No resource ${id}`);
  const item = r.drive_id && r.item_id ? await graph<DriveItem>(`/drives/${r.drive_id}/items/${r.item_id}`).catch(() => itemOf(r.url)) : await itemOf(r.url);
  if (!force && r.markdown && item.lastModifiedDateTime === r.modified_at) return run("UPDATE resource SET last_refresh = CURRENT_TIMESTAMP WHERE id = ?", id);
  await readInto(id, { ...item, parentReference: { driveId: item.parentReference?.driveId ?? r.drive_id! } });
}

/** The resources' list as the AI first sees it (names and sizes; the markdown is read in SQL). */
export const resourceList = (ids?: number[]) =>
  rows<{ id: number; name: string; type: string | null; description: string | null; characters: number | null; error: string | null }>(
    `SELECT id, name, type, description, characters, error FROM resource WHERE (public = 1 OR owner_id = ?)${ids ? ` AND id IN (${ids.map(Number).join(",") || "0"})` : ""} ORDER BY name`,
    currentUserId(),
  );
