/**
 * A Teams message as it was written: its own HTML, rebuilt from the few elements a message is made of (other people
 * write it: no attribute, address or element is taken as it comes).
 */
import { createElement, useMemo, type ReactNode } from "react";

const TAGS = new Set(["p", "div", "span", "br", "b", "strong", "i", "em", "u", "s", "strike", "del", "sub", "sup", "code", "pre", "blockquote", "ul", "ol", "li", "table", "thead", "tbody", "tr", "td", "th", "h1", "h2", "h3", "h4", "h5", "h6", "hr"]);
const DROPPED = new Set(["script", "style", "iframe", "object", "embed", "svg", "math", "template", "form", "input", "button", "link", "meta", "title"]);
/** Pictures shown from elsewhere: the assistant's (OneDrive) and Teams' own GIFs. */
const PICTURES = /^https:\/\/([\w-]+\.)*(sharepoint\.com|giphy\.com|tenor\.com|teams\.microsoft\.com|office\.net)\//i;

const web = (url: string | null) => (url && /^(https?:|mailto:)/i.test(url.trim()) ? url.trim() : undefined);

function nodes(parent: Node, picture: (content: string) => string): ReactNode[] {
  return [...parent.childNodes].map((n, key): ReactNode => {
    if (n.nodeType === Node.TEXT_NODE) return n.textContent;
    if (!(n instanceof Element)) return null;
    const tag = n.tagName.toLowerCase();
    if (DROPPED.has(tag) || tag === "attachment") return null;
    if (tag === "emoji") return n.getAttribute("alt");
    if (tag === "at") return <span key={key} className="font-medium text-[var(--teams)]">{n.textContent}</span>;
    if (tag === "a") {
      const href = web(n.getAttribute("href"));
      return href ? <a key={key} href={href} target="_blank" rel="noreferrer" className="text-[var(--teams)] underline underline-offset-2">{nodes(n, picture)}</a> : <span key={key}>{nodes(n, picture)}</span>;
    }
    if (tag === "img") {
      const src = n.getAttribute("src") ?? "";
      const own = src.match(/hostedContents\/([^/"]+)\/\$value/)?.[1];
      const alt = n.getAttribute("alt") ?? "";
      // An emoji or a sticker written as a picture keeps its size.
      const width = Number(n.getAttribute("width")) || undefined;
      const shown = own ? picture(own) : PICTURES.test(src) ? src : undefined;
      return shown ? <img key={key} src={shown} alt={alt} loading="lazy" referrerPolicy="no-referrer" style={width ? { width } : undefined} className="my-1 max-h-96 max-w-full rounded-lg" /> : <span key={key} className="text-muted-foreground">[{alt || "picture"}]</span>;
    }
    const span = (name: string) => Math.min(50, Number(n.getAttribute(name)) || 1);
    const inside = tag === "br" || tag === "hr" ? undefined : nodes(n, picture);
    if (!TAGS.has(tag)) return <span key={key}>{inside}</span>;
    return createElement(tag, { key, ...(tag === "td" || tag === "th" ? { colSpan: span("colspan"), rowSpan: span("rowspan") } : {}) }, ...(inside ?? []));
  });
}

/** `picture`: the address of a picture pasted in the message, from its id. */
export function TeamsHtml({ html, picture }: { html: string; picture: (content: string) => string }) {
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const content = useMemo(() => nodes(new DOMParser().parseFromString(html, "text/html").body, picture), [html]);
  return <div className="teams-message min-w-0 wrap-anywhere">{content}</div>;
}
