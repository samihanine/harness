/**
 * Confluence pages as documents: a page's link (Cloud or Data Center; `/wiki/x/<code>` short links, `/pages/<id>`,
 * `viewpage.action?pageId=`, `/display/<space>/<title>`) read through the REST API, its storage format turned into
 * markdown, its title as the document's name. Settings › Confluence (or the .env file): the address, an email and an
 * API token (Cloud: Basic), or a personal access token without email (Data Center: Bearer). Nothing set: an error.
 */
import { DOMParser } from "@xmldom/xmldom";
import { settings } from "../settings";

export type ConfluencePage = { id: string; title: string; version: number; when?: string; markdown: string; webUrl: string };

const NOT_SET = "Confluence is not set up: give its address, your email and an API token in Settings › Confluence (or CONFLUENCE_API_URL, CONFLUENCE_EMAIL and CONFLUENCE_API_KEY in the .env file).";

async function config() {
  const c = (await settings()).confluence;
  if (!c.url.trim() || !c.key.trim()) throw new Error(NOT_SET);
  return { ...c, base: c.url.trim().replace(/\/+$/, "") };
}

async function call<T = any>(path: string): Promise<T> {
  const { base, email, key } = await config();
  const auth = email.trim() ? `Basic ${Buffer.from(`${email.trim()}:${key.trim()}`).toString("base64")}` : `Bearer ${key.trim()}`;
  const r = await fetch(`${base}${path}`, { signal: AbortSignal.timeout(20_000), headers: { Accept: "application/json", Authorization: auth } });
  const text = await r.text();
  const body = text ? (() => { try { return JSON.parse(text); } catch { return text; } })() : null;
  if (r.status === 401 || r.status === 403) throw new Error(`Confluence refused the key (HTTP ${r.status}). Check the email and the token in Settings › Confluence.`);
  if (r.status === 404) throw new Error("No such Confluence page (or the key may not read it).");
  if (!r.ok) throw new Error(`Confluence error ${r.status}: ${typeof body === "string" ? body.slice(0, 300) : (body?.message ?? JSON.stringify(body).slice(0, 300))}`);
  return body as T;
}

/** Whether a link is a Confluence page: the configured site, or the shape of a Confluence address. */
export async function isConfluenceLink(url: string) {
  let u: URL;
  try {
    u = new URL(url.trim());
  } catch {
    return false;
  }
  const site = (await settings()).confluence.url.trim();
  if (site && (() => { try { return new URL(site).host === u.host; } catch { return false; } })()) return true;
  return /atlassian\.net$/i.test(u.host) || /\/wiki\/|\/display\/|viewpage\.action|\/x\/[\w-]+$/.test(u.pathname);
}

/** A short link's code (`/x/<code>`): the page id, little-endian, in base64 (`-` for `/`, `_` for `+`, padded with A). */
export function tinyId(code: string) {
  let s = code.replace(/-/g, "/").replace(/_/g, "+");
  s += "A".repeat((4 - (s.length % 4)) % 4);
  const bytes = Buffer.from(s, "base64");
  let id = 0n;
  for (let i = bytes.length - 1; i >= 0; i--) id = (id << 8n) | BigInt(bytes[i]);
  return id.toString();
}

/** The page id of a link (looked up by space and title for `/display/` links). */
export async function pageIdOf(url: string): Promise<string> {
  const u = new URL(url.trim());
  const byQuery = u.searchParams.get("pageId");
  if (byQuery && /^\d+$/.test(byQuery)) return byQuery;
  const byPath = u.pathname.match(/\/pages\/(?:edit-v2\/|edit\/)?(\d+)/);
  if (byPath) return byPath[1];
  const tiny = u.pathname.match(/\/x\/([\w-]+)\/?$/);
  if (tiny) return tinyId(tiny[1]);
  const display = u.pathname.match(/\/display\/([^/]+)\/([^/]+)/);
  if (display) {
    const title = decodeURIComponent(display[2].replace(/\+/g, " "));
    const found = await call<{ results: { id: string }[] }>(`/rest/api/content?spaceKey=${encodeURIComponent(display[1])}&title=${encodeURIComponent(title)}&limit=1`);
    if (found.results[0]) return String(found.results[0].id);
    throw new Error(`No Confluence page "${title}" in space ${display[1]}.`);
  }
  throw new Error("This Confluence link names no page: give the link of a page (…/pages/<id>/…, …/x/<code>, viewpage.action?pageId=…).");
}

/** A page read whole: title, version, markdown. */
export async function readConfluencePage(url: string, id?: string): Promise<ConfluencePage> {
  const { base } = await config();
  const pageId = id ?? (await pageIdOf(url));
  const p = await call(`/rest/api/content/${pageId}?expand=body.storage,version`);
  const webui = p._links?.webui ? `${p._links.base ?? base}${p._links.webui}` : url;
  return { id: String(p.id), title: p.title, version: p.version?.number ?? 1, when: p.version?.when, markdown: toMarkdown(p.body?.storage?.value ?? ""), webUrl: webui };
}

/** The page's version and date only (a refresh reads it whole when it changed). */
export async function confluenceVersion(id: string) {
  const p = await call(`/rest/api/content/${id}?expand=version`);
  return { version: p.version?.number as number | undefined, when: p.version?.when as string | undefined };
}

/** "Test the connection": the current user as Confluence sees them. */
export async function testConfluence() {
  const t = Date.now();
  const me = await call<{ displayName?: string; publicName?: string; username?: string }>("/rest/api/user/current");
  return `Confluence answered as ${me.displayName ?? me.publicName ?? me.username ?? "an anonymous user"} (${Date.now() - t} ms).`;
}

/* ------------------------------------- Storage format → markdown ------------------------------------- */

type N = { nodeType: number; nodeName: string; textContent: string | null; childNodes: ArrayLike<N>; getAttribute?: (n: string) => string | null };
const children = (n: N) => Array.from(n.childNodes ?? []);
const tag = (n: N) => n.nodeName.toLowerCase();

export function toMarkdown(html: string) {
  const escaped = html
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, (_, t: string) => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"))
    .replace(/&nbsp;/g, "&#160;");
  // Confluence's own tags (ac:, ri:) come without their namespace declarations: added, or the parser refuses them.
  const doc = new DOMParser({ onError: () => undefined } as never).parseFromString(`<body xmlns:ac="http://atlassian.com/content" xmlns:ri="http://atlassian.com/resource/identifier" xmlns:at="http://atlassian.com/template">${escaped}</body>`, "text/html") as unknown as { getElementsByTagName: (t: string) => ArrayLike<N> };
  const body = doc.getElementsByTagName("body")[0];
  return body ? block(body).replace(/\n{3,}/g, "\n\n").trim() : "";
}

function inline(node: N): string {
  if (node.nodeType === 3) return (node.textContent ?? "").replace(/\s+/g, " ");
  if (node.nodeType !== 1) return "";
  const inner = () => children(node).map(inline).join("");
  switch (tag(node)) {
    case "strong":
    case "b":
      return inner().trim() ? `**${inner().trim()}**` : "";
    case "em":
    case "i":
      return inner().trim() ? `*${inner().trim()}*` : "";
    case "code":
      return `\`${node.textContent ?? ""}\``;
    case "a":
      return `[${inner().trim()}](${node.getAttribute?.("href") ?? ""})`;
    case "br":
      return "  \n";
    case "img":
      return `![${node.getAttribute?.("alt") ?? ""}](${node.getAttribute?.("src") ?? ""})`;
    case "ri:page":
      return node.getAttribute?.("ri:content-title") ?? "";
    case "ri:user":
      return "@user";
    default:
      return inner();
  }
}

function block(node: N, depth = 0): string {
  return children(node)
    .map((c) => {
      if (c.nodeType !== 1) return inline(c).trim() ? `${inline(c).trim()}\n\n` : "";
      const t = tag(c);
      if (/^h[1-6]$/.test(t)) return `${"#".repeat(Number(t[1]))} ${inline(c).trim()}\n\n`;
      if (t === "p") return inline(c).trim() ? `${inline(c).trim()}\n\n` : "";
      if (t === "hr") return "---\n\n";
      if (t === "blockquote") return `${block(c).trim().split("\n").map((l) => `> ${l}`).join("\n")}\n\n`;
      if (t === "pre") return `\`\`\`\n${(c.textContent ?? "").replace(/\n+$/, "")}\n\`\`\`\n\n`;
      if (t === "ul" || t === "ol") return `${list(c, depth)}\n`;
      if (t === "table") return `${table(c)}\n\n`;
      if (t === "ac:structured-macro") {
        const code = findAll(c, "ac:plain-text-body")[0]?.textContent;
        return code != null ? `\`\`\`\n${code.replace(/\n+$/, "")}\n\`\`\`\n\n` : block(c, depth);
      }
      if (t === "ac:parameter" || t === "ac:image") return "";
      return block(c, depth);
    })
    .join("");
}

function findAll(n: N, name: string): N[] {
  const out: N[] = [];
  const walk = (x: N) => children(x).forEach((c) => (c.nodeType === 1 && tag(c) === name && out.push(c), walk(c)));
  walk(n);
  return out;
}

function list(node: N, depth: number): string {
  const ordered = tag(node) === "ol";
  return children(node)
    .filter((li) => li.nodeType === 1 && tag(li) === "li")
    .map((li, i) => {
      const nested = children(li).filter((c) => c.nodeType === 1 && ["ul", "ol"].includes(tag(c)));
      const text = children(li).filter((c) => !(c.nodeType === 1 && ["ul", "ol"].includes(tag(c)))).map(inline).join(" ").replace(/\s+/g, " ").trim();
      return `${"  ".repeat(depth)}${ordered ? `${i + 1}.` : "-"} ${text}\n${nested.map((n) => list(n, depth + 1)).join("")}`;
    })
    .join("");
}

function table(node: N): string {
  const rows = findAll(node, "tr").map((tr) => children(tr).filter((c) => c.nodeType === 1).map((c) => block(c).trim().replace(/\n+/g, " ").replace(/\|/g, "\\|")));
  if (!rows.length) return "";
  const width = Math.max(...rows.map((r) => r.length));
  const line = (r: string[]) => `| ${Array.from({ length: width }, (_, i) => r[i] ?? "").join(" | ")} |`;
  return [line(rows[0]), `| ${Array.from({ length: width }, () => "---").join(" | ")} |`, ...rows.slice(1).map(line)].join("\n");
}
