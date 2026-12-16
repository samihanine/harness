import { afterAll, expect, mock, test } from "bun:test";

const calls: { path: string; method?: string; body?: unknown }[] = [];
let members: { userId?: string }[] = [{ userId: "me" }, { userId: "colleague" }];
let denied = false;
let sharePath = "";
let gifs: { id: string; links: { link: { scope: string; type: string }; expirationDateTime?: string }[] }[] = [];
mock.module("../../server/ms/api", () => ({
  graph: async (path: string, method?: string, body?: unknown) => {
    calls.push({ path, method, body });
    if (path === "/me?$select=id,displayName") return { id: "me", displayName: "Me" };
    if (path.startsWith("/chats/") && path.endsWith("?$expand=members")) return { id: "chat", chatType: "group", members };
    if (path === "/me/drive/root:/Assistant attachments?$select=id") return { id: "folder" };
    if (path.endsWith(":/createUploadSession")) return { uploadUrl: "https://upload.example.test/session" };
    if (path.endsWith("/invite")) return { value: denied ? [{ error: { message: "denied" } }] : [{}] };
    if (path.startsWith("/me/drive/items/file?")) return { id: "file", name: "test 1.xlsx", eTag: "\"{153FA47D-18C9-4179-BE08-9879815A9F90},2\"", webUrl: "https://example.test/_layouts/15/Doc.aspx?sourcedoc=x", webDavUrl: "https://example.test/Documents/Assistant%20attachments/test%201.xlsx" };
    if (path.includes("/messages?")) return { value: [{ id: "source-message", messageType: "message", body: { contentType: "text", content: "" }, attachments: [{ name: "source.pbix", contentType: "reference", contentUrl: "https://contoso.sharepoint.com/shared-file" }] }] };
    if (path.endsWith("/messages") && method === "POST") return { id: "message" };
    // GIFs: not on OneDrive yet (404), then their public link and the links to renew.
    if (path.startsWith("/me/drive/root:/Assistant gifs/") && path.endsWith("?$select=id,webUrl")) throw Object.assign(new Error("itemNotFound"), { status: 404 });
    if (path.endsWith("/createLink")) return { id: "perm", link: { scope: "anonymous", type: "view", webUrl: `https://contoso-my.sharepoint.com/:i:/p/me/TOKEN-${path.split("/")[4]}` } };
    if (path.startsWith("/me/drive/root:/Assistant gifs:/children")) return { value: gifs.map((g) => ({ id: g.id, name: `${g.id}.gif`, webUrl: `https://contoso-my.sharepoint.com/personal/me_contoso_com/Documents/Assistant%20gifs/${g.id}.gif`, file: {} })) };
    if (path.endsWith("/permissions")) return { value: gifs.find((g) => path.includes(`/items/${g.id}/`))?.links ?? [] };
    throw new Error(`Unexpected Graph call ${path}`);
  },
  request: async (_service: string, path: string) => {
    if (path.includes("Assistant gifs") && path.includes(":/content")) return Response.json({ id: "gif", webUrl: "https://contoso-my.sharepoint.com/personal/me_contoso_com/Documents/Assistant%20gifs/x.gif" }, { status: 201 });
    sharePath = path;
    return new Response(new Uint8Array([1, 2, 3]));
  },
}));
const originalFetch = globalThis.fetch;
const ranges: string[] = [];
globalThis.fetch = Object.assign(async (_input: Parameters<typeof fetch>[0], init?: Parameters<typeof fetch>[1]) => {
  const headers = new Headers(init?.headers);
  ranges.push(headers.get("Content-Range") ?? "");
  const last = ranges.length % 2 === 0;
  return last ? Response.json({ id: "file", webUrl: "https://example.test/file" }, { status: 201 }) : Response.json({}, { status: 202 });
}, { preconnect: originalFetch.preconnect });
const { renewGifLinks, teamsApi } = await import("../../server/teams/api");
afterAll(() => { globalThis.fetch = originalFetch; mock.restore(); });

test("uploads in chunks and shares the attachment only with the chat's other member", async () => {
  const id = await teamsApi().send("chat", "<p>Done</p>", undefined, [{ name: "test.xlsx", data: new Uint8Array(5 * 1024 * 1024 + 1), type: "application/test" }]);
  expect(id).toBe("message");
  expect(ranges).toEqual(["bytes 0-5242879/5242881", "bytes 5242880-5242880/5242881"]);
  const invite = calls.find((c) => c.path.endsWith("/invite"));
  expect(invite?.body).toEqual({ recipients: [{ objectId: "colleague" }], requireSignIn: true, sendInvitation: false, roles: ["read"] });
  const sent = calls.find((c) => c.path.endsWith("/messages"))?.body as { body: { content: string }; attachments: { id: string; name: string; contentType: string }[] };
  // Teams finds the file by the GUID of its eTag, its own path and the name OneDrive kept (renamed: "test 1.xlsx").
  expect(sent.attachments[0].id).toBe("153fa47d-18c9-4179-be08-9879815a9f90");
  expect(sent.attachments[0].name).toBe("test 1.xlsx");
  expect((sent.attachments[0] as { contentUrl?: string }).contentUrl).toBe("https://example.test/Documents/Assistant%20attachments/test%201.xlsx");
  expect(sent.attachments[0].contentType).toBe("reference");
  expect(sent.body.content).toContain(`<attachment id="${sent.attachments[0].id}"></attachment>`);
});

test("reads a Teams PBIX through Graph's share endpoint", async () => {
  const file = await teamsApi().attachment!("chat", "source-message");
  expect(file.name).toBe("source.pbix");
  expect(file.data).toEqual(new Uint8Array([1, 2, 3]));
  expect(sharePath).toStartWith("/shares/u!");
  expect(sharePath).toEndWith("/driveItem/content");
  await expect(teamsApi().attachment!("chat", "missing")).rejects.toThrow("not found");
});

test("refuses to send when recipients are unknown or sharing is denied", async () => {
  calls.length = 0;
  members = [{ userId: "me" }, {}];
  await expect(teamsApi().send("chat", "", undefined, [{ name: "x", data: new Uint8Array([1]), type: "" }])).rejects.toThrow("every chat member");
  expect(calls.some((c) => c.path.endsWith("/messages"))).toBe(false);
  members = [{ userId: "me" }, { userId: "colleague" }];
  denied = true;
  ranges.length = 1;
  await expect(teamsApi().send("chat", "", undefined, [{ name: "x", data: new Uint8Array([1]), type: "" }])).rejects.toThrow("denied");
  expect(calls.some((c) => c.path.endsWith("/messages"))).toBe(false);
});

test("a GIF is shown from its public view link (read directly, no session), not from an address that expires within the hour", async () => {
  calls.length = 0;
  await teamsApi().send("chat", "<p>Hi</p>", new Uint8Array([0x47, 0x49, 0x46, 1, 2, 3]));
  const link = calls.find((c) => c.path.endsWith("/createLink"));
  expect(link?.body).toMatchObject({ type: "view", scope: "anonymous" });
  const days = (Date.parse((link?.body as { expirationDateTime: string }).expirationDateTime) - Date.now()) / 86400_000;
  expect(days).toBeGreaterThan(29);
  const sent = calls.find((c) => c.path.endsWith("/messages") && c.method === "POST")?.body as { body: { content: string } };
  expect(sent.body.content).toContain('<img src="https://contoso-my.sharepoint.com/personal/me_contoso_com/_layouts/15/download.aspx?share=TOKEN-gif"');
});

test("the GIF links expiring within 10 days are renewed, the others and the GIFs never shared are left alone", async () => {
  calls.length = 0;
  const inDays = (n: number) => new Date(Date.now() + n * 86400_000).toISOString();
  gifs = [
    { id: "soon", links: [{ link: { scope: "anonymous", type: "view" }, expirationDateTime: inDays(3) }] },
    { id: "later", links: [{ link: { scope: "anonymous", type: "view" }, expirationDateTime: inDays(25) }] },
    { id: "private", links: [] },
  ];
  expect(await renewGifLinks()).toBe(1);
  expect(calls.filter((c) => c.path.endsWith("/createLink")).map((c) => c.path)).toEqual(["/me/drive/items/soon/createLink"]);
});