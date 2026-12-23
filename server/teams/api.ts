/**
 * Teams through Microsoft Graph, as the signed-in user (Chat.ReadWrite of the Office sign-in): the user's chats
 * (group and one-to-one), a chat's last message (one light call, every few seconds), its messages, their
 * pictures, and sending a message (with a GIF shown from its public OneDrive link). Replaceable for the checks (a fake chat).
 */
import { graph, request } from "../ms/api";
import type { AttachmentData } from "./documents";

export type TeamsMessage = { id: string; createdDateTime: string; messageType: string; deletedDateTime?: string | null; lastEditedDateTime?: string | null; from?: { user?: { id: string; displayName: string } | null; application?: { displayName?: string } | null } | null; body: { contentType: string; content: string }; attachments?: { contentType: string; name?: string; contentUrl?: string; /** A quoted message: JSON. */ content?: string | null }[]; mentions?: { mentioned?: { user?: { displayName?: string } } }[] };
/** The message an answer quotes. */
export type ReplyRef = { id: string; sender: string; senderId: string; preview: string };
export type TeamsChat = { id: string; topic?: string | null; chatType: string; members?: { displayName?: string; userId?: string | null }[]; "members@odata.nextLink"?: string; lastMessagePreview?: { id: string; createdDateTime: string; body?: { content?: string } } | null };

export type TeamsApi = {
  me(signal?: AbortSignal): Promise<{ id: string; displayName: string }>;
  chat(chatId: string, signal?: AbortSignal): Promise<TeamsChat>;
  lastMessage(chatId: string): Promise<{ id: string; createdDateTime: string } | undefined>;
  /** The latest messages, or those sent before a time. */
  messages(chatId: string, top: number, signal?: AbortSignal, before?: string): Promise<TeamsMessage[]>;
  /** One picture pasted in a message (its hosted content). */
  picture?(chatId: string, messageId: string, contentId: string): Promise<Response>;
  pictures(chatId: string, message: TeamsMessage): Promise<{ mediaType: string; data: string }[]>;
  /** A file attached to a message of the chat (the only one, or the one named). */
  attachment?(chatId: string, messageId: string, name?: string, pattern?: RegExp): Promise<{ name: string; data: Uint8Array }>;
  /** `images`: pictures shown in the message (a pivot table, a screenshot); `attachments`: files shared with the chat. */
  send(chatId: string, html: string, gif?: Uint8Array, attachments?: AttachmentData[], images?: AttachmentData[], reply?: ReplyRef): Promise<string>;
  /** Replaces the content of a message sent as the user (the live answer: typing, progress, final text). */
  edit?(chatId: string, messageId: string, html: string, gif?: Uint8Array, attachments?: AttachmentData[], images?: AttachmentData[], reply?: ReplyRef): Promise<void>;
  remove?(chatId: string, messageId: string): Promise<void>;
};

async function attachmentFolder() {
  try {
    return await graph<{ id: string }>("/me/drive/root:/Assistant attachments?$select=id");
  } catch (e) {
    if (!(e instanceof Error && "status" in e && e.status === 404)) throw e;
  }
  try {
    return await graph<{ id: string }>("/me/drive/root/children", "POST", { name: "Assistant attachments", folder: {}, "@microsoft.graph.conflictBehavior": "fail" });
  } catch (e) {
    if (!(e instanceof Error && "status" in e && e.status === 409)) throw e;
    return graph<{ id: string }>("/me/drive/root:/Assistant attachments?$select=id");
  }
}

/**
 * A file of OneDrive as Teams finds it in a message: its id is the GUID of the file's eTag (another id gives
 * "File not found" when it is opened), its address the file's own path (webDavUrl; webUrl is a viewer page for
 * Office files), its name the one OneDrive kept (renamed when a file of the same name was already there).
 */
export async function referenceOf(itemId: string) {
  const file = await graph<{ name?: string; eTag?: string; webUrl?: string; webDavUrl?: string }>(`/me/drive/items/${encodeURIComponent(itemId)}?$select=id,name,eTag,webUrl,webDavUrl`);
  const guid = file.eTag?.match(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i)?.[0];
  const url = file.webDavUrl ?? file.webUrl;
  if (!guid || !file.name || !url?.startsWith("https://")) throw new Error("OneDrive did not give the file's id and address: the attachment cannot be linked in Teams.");
  return { id: guid.toLowerCase(), name: file.name, contentUrl: url, contentType: "reference" as const };
}

/** Upload and grant read access only to the actual chat members, not the whole organisation. */
async function hostAttachments(chatId: string, attachments: AttachmentData[]) {
  if (!attachments.length) return [];
  // Not the 20 s of the chat's watching loop: /me and the members can take long, and Graph throttling is retried.
  const [chat, me, folder] = await Promise.all([graphApi.chat(chatId, AbortSignal.timeout(90_000)), graphApi.me(AbortSignal.timeout(90_000)), attachmentFolder()]);
  if (!chat.members?.length || chat["members@odata.nextLink"] || chat.members.some((m) => !m.userId)) throw new Error("Cannot determine every chat member; the files were not shared.");
  const recipients = [...new Set(chat.members.map((m) => m.userId!).filter((id) => id !== me.id))].map((objectId) => ({ objectId }));
  const result: { id: string; name: string; contentUrl: string; contentType: "reference" }[] = [];
  for (const attachment of attachments) {
    const name = attachment.name.replace(/[\\/:*?"<>|#%]/g, "_").slice(0, 180);
    if (!name || !attachment.data.length) throw new Error("Cannot attach an empty file.");
    const session = await graph<{ uploadUrl: string }>(`/me/drive/items/${encodeURIComponent(folder.id)}:/${encodeURIComponent(name)}:/createUploadSession`, "POST", { item: { "@microsoft.graph.conflictBehavior": "rename", name } });
    if (!session.uploadUrl?.startsWith("https://")) throw new Error("OneDrive did not provide a secure upload session.");
    const chunkSize = 5 * 1024 * 1024;
    let item: { id?: string; webUrl?: string } | undefined;
    for (let start = 0; start < attachment.data.length; start += chunkSize) {
      const end = Math.min(start + chunkSize, attachment.data.length);
      const chunk = attachment.data.slice(start, end);
      const response = await fetch(session.uploadUrl, { method: "PUT", headers: { "Content-Length": String(chunk.length), "Content-Range": `bytes ${start}-${end - 1}/${attachment.data.length}` }, body: chunk as unknown as BodyInit });
      if (!response.ok) throw new Error(`OneDrive attachment upload failed (${response.status}): ${(await response.text()).slice(0, 300)}`);
      if (response.status !== 202) item = await response.json() as typeof item;
    }
    if (!item?.id) throw new Error("OneDrive did not finish uploading the attachment.");
    if (recipients.length) {
      const invitation = await graph<{ value?: { error?: { message?: string } }[] }>(`/me/drive/items/${encodeURIComponent(item.id)}/invite`, "POST", { recipients, requireSignIn: true, sendInvitation: false, roles: ["read"] });
      const failure = invitation.value?.find((permission) => permission.error);
      if (failure) throw new Error(`Could not share the attachment with every chat member: ${failure.error?.message ?? "permission refused"}`);
    }
    result.push(await referenceOf(item.id));
  }
  return result;
}

/*
 * GIFs: Teams flattens a GIF sent as a message's own picture, so it stays on the user's OneDrive ("Assistant gifs", one
 * file per content) and the message shows it from an address. Teams loads message pictures through its proxy,
 * without the user's session: the address must be public and must not expire — not the download address (one hour),
 * but a view-only "anyone with the link" link of that GIF, read directly (download.aspx?share=…: no cookie needed).
 * The tenant caps such links at 30 days: the same link is renewed (its address does not change), when the GIF is
 * sent again and by renewGifLinks, so the GIFs of old messages keep showing.
 */
const GIF_FOLDER = "Assistant gifs";
const LINK_DAYS = 30;
/** GIFs already linked (by content name): their public address, and when their link was last renewed. */
const hosted = new Map<string, { url: string; at: number }>();

/** A GIF's public link created, or renewed for another 30 days (the same link, its address unchanged): its direct address. */
async function publicGif(itemId: string, webUrl: string) {
  const path = `/me/drive/items/${encodeURIComponent(itemId)}/createLink`;
  const expirationDateTime = new Date(Date.now() + LINK_DAYS * 86400_000 - 3600_000).toISOString();
  // A tenant with a shorter cap refuses that date: its own default expiry is then taken.
  const created = await graph<{ link?: { webUrl?: string } }>(path, "POST", { type: "view", scope: "anonymous", expirationDateTime }).catch(() => graph<{ link?: { webUrl?: string } }>(path, "POST", { type: "view", scope: "anonymous" }));
  const token = created.link?.webUrl ? new URL(created.link.webUrl).pathname.split("/").filter(Boolean).pop() : undefined;
  const site = webUrl.match(/^https:\/\/[^/]+\/(?:personal|sites)\/[^/]+/i)?.[0];
  if (!token || !site) throw new Error("OneDrive did not give a public link for the GIF.");
  return `${site}/_layouts/15/download.aspx?share=${encodeURIComponent(token)}`;
}

/** A picture (GIF, or a PNG / JPEG shown in a message) in the user's OneDrive, uploaded once; its public address (renewed when older than a week). */
async function hostPicture(bytes: Uint8Array, ext = "gif", mime = "image/gif") {
  const gif = bytes;
  const name = `${new Bun.CryptoHasher("sha1").update(gif).digest("hex").slice(0, 16)}.${ext}`;
  const known = hosted.get(name);
  if (known && Date.now() - known.at < 7 * 86400_000) return known.url;
  const path = `/me/drive/root:/${GIF_FOLDER}/${name}`;
  let item = await graph<{ id?: string; webUrl?: string }>(`${path}?$select=id,webUrl`).catch((e) => {
    if (e instanceof Error && "status" in e && e.status === 404) return undefined;
    throw e;
  });
  if (!item?.id) {
    const r = await request("graph", `${path}:/content?@microsoft.graph.conflictBehavior=replace`, { method: "PUT", headers: { "Content-Type": mime }, body: gif as unknown as BodyInit });
    item = await r.json().catch(() => ({}));
    if (!r.ok || !item?.id || !item.webUrl) throw new Error(`The picture could not be put on OneDrive (${r.status} ${(item as { error?: { message?: string } })?.error?.message ?? ""})`.trim());
  }
  const url = await publicGif(item.id, item.webUrl!);
  hosted.set(name, { url, at: Date.now() });
  return url;
}
const hostGif = (gif: Uint8Array) => hostPicture(gif);
const hostImage = (image: AttachmentData) => hostPicture(image.data, /jpe?g/i.test(image.type) ? "jpg" : "png", /jpe?g/i.test(image.type) ? "image/jpeg" : "image/png");

/**
 * Renews the public link of every GIF of "Assistant gifs" that expires within 10 days (the same link: the messages
 * showing it keep their GIF). GIFs never sent publicly are left alone. Returns the number renewed.
 */
export async function renewGifLinks() {
  let next: string | undefined = `/me/drive/root:/${GIF_FOLDER}:/children?$top=200`;
  const files: { id: string; name: string; webUrl: string }[] = [];
  while (next) {
    const page: { value?: { id: string; name: string; webUrl: string; file?: unknown }[]; "@odata.nextLink"?: string } = await graph<{ value?: { id: string; name: string; webUrl: string; file?: unknown }[]; "@odata.nextLink"?: string }>(next).catch((e) => {
      if (e instanceof Error && "status" in e && e.status === 404) return {};
      throw e;
    });
    files.push(...(page.value ?? []).filter((f) => f.file && /\.(gif|png|jpe?g)$/i.test(f.name)));
    next = page["@odata.nextLink"];
  }
  let renewed = 0;
  for (const f of files) {
    const permissions = await graph<{ value?: { link?: { scope?: string; type?: string }; expirationDateTime?: string }[] }>(`/me/drive/items/${encodeURIComponent(f.id)}/permissions`);
    const link = permissions.value?.find((p) => p.link?.scope === "anonymous" && p.link.type === "view");
    if (!link) continue;
    if (link.expirationDateTime && Date.parse(link.expirationDateTime) - Date.now() > 10 * 86400_000) continue;
    hosted.set(f.name, { url: await publicGif(f.id, f.webUrl), at: Date.now() });
    renewed++;
  }
  return renewed;
}
const graphApi: TeamsApi = {
  me: (signal) => graph("/me?$select=id,displayName", undefined, undefined, signal ?? AbortSignal.timeout(20_000)),
  chat: (chatId, signal) => graph(`/chats/${encodeURIComponent(chatId)}?$expand=members`, undefined, undefined, signal ?? AbortSignal.timeout(20_000)),
  async lastMessage(chatId) {
    const r = await graph(`/chats/${encodeURIComponent(chatId)}?$expand=lastMessagePreview`, undefined, undefined, AbortSignal.timeout(20_000));
    return r.lastMessagePreview ?? undefined;
  },
  async messages(chatId, top, signal, before) {
    const r = await graph(`/chats/${encodeURIComponent(chatId)}/messages?$top=${Math.min(50, top)}&$orderby=createdDateTime desc${before ? `&$filter=createdDateTime lt ${new Date(before).toISOString()}` : ""}`, undefined, undefined, signal ?? AbortSignal.timeout(20_000));
    return r.value as TeamsMessage[];
  },
  async pictures(chatId, m) {
    // Pictures pasted in a message are its hosted contents (their links are in its HTML).
    const ids = [...m.body.content.matchAll(/hostedContents\/([^/"]+)\/\$value/g)].map((x) => x[1]);
    const out: { mediaType: string; data: string }[] = [];
    for (const id of ids.slice(0, 4)) {
      const r = await request("graph", `/chats/${encodeURIComponent(chatId)}/messages/${encodeURIComponent(m.id)}/hostedContents/${encodeURIComponent(id)}/$value`);
      if (r.ok) out.push({ mediaType: r.headers.get("content-type") ?? "image/png", data: Buffer.from(await r.arrayBuffer()).toString("base64") });
    }
    return out;
  },
  picture: (chatId, messageId, contentId) => request("graph", `/chats/${encodeURIComponent(chatId)}/messages/${encodeURIComponent(messageId)}/hostedContents/${encodeURIComponent(contentId)}/$value`, { signal: AbortSignal.timeout(20_000) }),
  async attachment(chatId, messageId, name, pattern) {
    const message = (await graphApi.messages(chatId, 50)).find((m) => m.id === messageId && !m.deletedDateTime);
    if (!message) throw new Error("Message not found among the last 50 messages.");
    const matches = (message.attachments ?? []).filter((a) => a.name && a.contentUrl && (!name || a.name === name) && (!pattern || pattern.test(a.name)));
    if (matches.length !== 1) throw new Error(matches.length ? "Several attachments match; specify the filename." : "No matching attachment.");
    const attachment = matches[0];
    const url = new URL(attachment.contentUrl!);
    if (url.protocol !== "https:") throw new Error("The attachment does not have a secure sharing link.");
    const shareId = `u!${Buffer.from(url.toString()).toString("base64url")}`;
    const response = await request("graph", `/shares/${shareId}/driveItem/content`);
    if (!response.ok) throw new Error(`Could not read the Teams attachment (${response.status}).`);
    return { name: attachment.name!, data: new Uint8Array(await response.arrayBuffer()) };
  },
  async send(chatId, html, gif, files = [], images = [], reply) {
    const post = async (quote?: ReplyRef) => graph(`/chats/${encodeURIComponent(chatId)}/messages`, "POST", await messageBody(chatId, html, gif, files, images, quote));
    // A quote Teams refuses must not lose the answer: sent again without it.
    const r = await post(reply).catch((e) => (reply ? post() : Promise.reject(e)));
    if (typeof r.id !== "string" || !r.id) throw new Error("Teams did not return a message id.");
    return r.id;
  },
  async edit(chatId, messageId, html, gif, files = [], images = [], reply) {
    const patch = async (quote?: ReplyRef) => graph(`/chats/${encodeURIComponent(chatId)}/messages/${encodeURIComponent(messageId)}`, "PATCH", await messageBody(chatId, html, gif, files, images, quote));
    await patch(reply).catch((e) => (reply ? patch() : Promise.reject(e)));
  },
  async remove(chatId, messageId) {
    await graph(`/me/chats/${encodeURIComponent(chatId)}/messages/${encodeURIComponent(messageId)}/softDelete`, "POST");
  },
};

/**
 * A message's body: its HTML, the pictures shown from their public OneDrive links (a GIF, a pivot table, a screenshot:
 * Graph only takes hosted contents as png / jpeg, and flattens a GIF), and the files shared with the chat.
 */
async function messageBody(chatId: string, html: string, gif: Uint8Array | undefined, files: AttachmentData[], images: AttachmentData[], reply?: ReplyRef) {
  const [url, pictures, hosted] = await Promise.all([gif ? hostGif(gif) : undefined, Promise.all(images.map(hostImage)), hostAttachments(chatId, files)]);
  // A quoted message (Teams' "reply"): a messageReference attachment shown above the text.
  const quote = reply ? [{ id: reply.id, contentType: "messageReference", contentUrl: "", content: JSON.stringify({ messageId: reply.id, messagePreview: reply.preview.slice(0, 120), messageSender: { user: { userIdentityType: "aadUser", id: reply.senderId, displayName: reply.sender } } }), name: "", thumbnailUrl: "" }] : [];
  const attachments = [...quote, ...hosted];
  const shown = pictures.map((src, i) => `<p><img src="${src}" alt="${(images[i].name || "image").replace(/[<>"&]/g, "")}" style="max-width:100%"></p>`).join("");
  const content = `${quote.map((a) => `<attachment id="${a.id}"></attachment>`).join("")}${url ? `${html}<p><img src="${url}" width="160" alt="gif"></p>` : html}${shown}${hosted.map((a) => `<attachment id="${a.id}"></attachment>`).join("")}`;
  return { body: { contentType: "html", content }, ...(attachments.length ? { attachments } : {}) };
}

let api: TeamsApi = graphApi;
export const teamsApi = () => api;
/** A fake Teams for the checks. */
export const useTeamsApi = (fake: TeamsApi) => void (api = fake);

/** A message's text (its HTML without tags). */
export const messageText = (m: TeamsMessage) =>
  m.body.content
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li)>/gi, "\n")
    .replace(/<img[^>]*>/gi, "[picture]")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, "\n\n")
    .trim();

/** The chat id of a Teams link (https://teams.microsoft.com/l/chat/<id>/…), or of a bare id (19:…@thread.v2, 19:…@unq.gbl.spaces, 48:notes). */
export function chatIdOf(link: string) {
  const text = link.trim();
  const m = text.match(/\/l\/chat\/([^/?#]+)/i);
  const id = m ? decodeURIComponent(m[1]) : /^(19|48):[^\s/]+$/.test(text) ? text : undefined;
  if (!id) throw new Error("This is not the link of a Teams chat. In Teams: right-click the chat › Copy link.");
  return id;
}

/** A chat's name: its topic, else its members. */
export const chatName = (c: TeamsChat, me?: { id?: string; displayName?: string }) => {
  if (c.topic) return c.topic;
  const members = c.members ?? [];
  const isMe = (m: { userId?: string | null; displayName?: string }) => (me?.id && m.userId ? m.userId === me.id : m.displayName === me?.displayName);
  const others = members.filter((m) => !isMe(m)).map((m) => m.displayName).filter(Boolean);
  if (others.length) return others.join(", ");
  // Only me in it: the chat with myself; nobody named: a contact Teams gives no name for.
  return members.length && members.every(isMe) ? `${me?.displayName ?? "Me"} (you)` : "Unnamed chat";
};
