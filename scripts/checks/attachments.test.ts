/** Files the user gives: a pasted picture kept, copied in the folder; a SharePoint link opened like an attachment (Graph made up here). */
import { afterAll, expect, mock, test } from "bun:test";
import { existsSync, realpathSync } from "node:fs";
import { mkdir, mkdtemp, readFile as bytes, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import ExcelJS from "exceljs";

const dir = realpathSync(await mkdtemp(join(tmpdir(), "assistant-attachments-")));
process.env.HUB_DATA_DIR = join(dir, "data");
process.env.HUB_DB = join(dir, "test.db");
const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/l9sAAAAASUVORK5CYII=", "base64");
const book = new ExcelJS.Workbook();
book.addWorksheet("Plan").addRows([["Country", "Amount"], ["France", 12]]);
const files: Record<string, { name: string; data?: Uint8Array; folder?: string[]; size?: number }> = {
  x: { name: "Budget.xlsx", data: new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer) },
  t: { name: "note.md", data: new TextEncoder().encode("The target is 42.") },
  p: { name: "photo.png", data: png },
  z: { name: "model.pbix", data: new Uint8Array([80, 75, 0, 1]) },
  huge: { name: "huge.zip", size: 1e9 },
  dir: { name: "Shared", folder: ["x", "sub"] },
  sub: { name: "Notes", folder: ["t"] },
};
const links: Record<string, string> = {
  "https://corp.sharepoint.com/:x:/s/team/Eabc?e=1": "x", "https://corp.sharepoint.com/:i:/s/team/p": "p", "https://corp.sharepoint.com/z": "z",
  "https://corp.sharepoint.com/huge": "huge", "https://corp.sharepoint.com/:f:/s/team/dir": "dir", "https://corp.sharepoint.com/sites/team/Shared%20Documents/note.md": "t",
};
const item = (id: string) => ({ id, name: files[id].name, webUrl: "", size: files[id].size ?? files[id].data?.byteLength, lastModifiedDateTime: "2026-12-01T00:00:00Z", parentReference: { driveId: "d" }, ...(files[id].folder ? { folder: { childCount: 1 } } : { file: {} }) });
let downloads = 0;
const real = await import("../../server/ms/api");
mock.module("../../server/ms/api", () => ({
  ...real,
  graph: async (path: string) => {
    const share = path.match(/^\/shares\/u!([^/]+)\/driveItem$/)?.[1];
    if (share) {
      const id = links[Buffer.from(share, "base64url").toString()];
      if (!id) throw new Error("accessDenied");
      return item(id);
    }
    return { value: files[path.match(/items\/(\w+)\/children/)![1]].folder!.map(item) };
  },
  request: async (_s: string, path: string) => (downloads++, new Response(files[path.match(/items\/(\w+)\/content/)![1]].data as BodyInit)),
}));
const { asUser, run } = await import("../../server/db");
const { createProject } = await import("../../server/projects");
const { openSharePoint } = await import("../../src/tools/files/sharepoint");
const { moveFile } = await import("../../src/tools/files/files");
const { shareLinks } = await import("../../server/library/resources");
const { screenAgent } = await import("../../server/agent/screens");
afterAll(() => (mock.restore(), rm(dir, { recursive: true, force: true })));
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A')");
await mkdir(join(dir, "p"));
const project = await asUser(1, () => createProject({ name: "P", path: join(dir, "p") }));
const ctx: any = { userId: 1, scope: {}, project, conversation: { id: "c", scratch: {} }, status: () => undefined, effect: () => undefined, signal: new AbortController().signal };
const open = (args: any) => asUser(1, async () => { const o = await openSharePoint.run(openSharePoint.args.parse(args), ctx); return typeof o === "string" ? { text: o, images: undefined } : o; });
const move = (args: any) => asUser(1, async () => String(await moveFile.run(moveFile.args.parse(args), ctx)));

test("a link's file is copied in the project and read; the same version is not copied twice", async () => {
  const url = "https://corp.sharepoint.com/:x:/s/team/Eabc?e=1";
  const first = await open({ url });
  expect(first.text).toContain("attachments/Budget.xlsx");
  expect(first.text).toContain("Plan");
  const n = downloads;
  expect((await open({ url })).text).toContain("Already copied");
  expect(downloads).toBe(n);
  expect(await readdir(join(project.path, "attachments"))).toEqual(["Budget.xlsx"]);
});

test("a picture is seen, a file no tool reads as text is still there", async () => {
  expect((await open({ url: "https://corp.sharepoint.com/:i:/s/team/p" })).images?.length).toBe(1);
  expect((await open({ url: "https://corp.sharepoint.com/z", folder: "reports" })).text).toContain("reports/model.pbix");
  expect(existsSync(join(project.path, "reports/model.pbix"))).toBe(true);
});

test("a folder is listed, its files opened by name", async () => {
  const url = "https://corp.sharepoint.com/:f:/s/team/dir";
  expect((await open({ url })).text).toContain("Notes/");
  expect((await open({ url, file: "notes/note.md" })).text).toContain("The target is 42.");
  await expect(open({ url, file: "nothing.md" })).rejects.toThrow("There: Budget.xlsx, Notes");
});

test("a link the user cannot open, too big a file, a place outside the project are refused", async () => {
  await expect(open({ url: "https://corp.sharepoint.com/secret" })).rejects.toThrow("cannot be opened with your Microsoft account");
  await expect(open({ url: "https://corp.sharepoint.com/huge" })).rejects.toThrow("too big");
  await expect(open({ url: "https://corp.sharepoint.com/z", folder: "../out" })).rejects.toThrow();
});

test("the browser's address of a library and a Teams file link are the file's", async () => {
  const page = "https://corp.sharepoint.com/sites/team/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Fteam%2FShared%20Documents%2Fnote%2Emd&parent=x";
  expect(shareLinks(page)[0]).toBe("https://corp.sharepoint.com/sites/team/Shared%20Documents/note.md");
  expect((await open({ url: page, folder: "a" })).text).toContain("42");
  expect(shareLinks(`https://teams.microsoft.com/l/file/1?objectUrl=${encodeURIComponent("https://corp.sharepoint.com/z")}`)).toEqual(["https://corp.sharepoint.com/z"]);
});

test("a pasted picture is copied in the folder, whole, under a name or in a folder", async () => {
  await writeFile(join(project.path, "attachments/image.png"), png);
  await mkdir(join(project.path, "images"));
  expect(await move({ from: "attachments/image.png", to: "images", copy: true })).toContain("images/image.png");
  expect(await move({ from: "attachments/image.png", to: "logo.png", copy: true })).toContain("logo.png");
  expect((await bytes(join(project.path, "logo.png"))).equals(png)).toBe(true);
  expect(existsSync(join(project.path, "attachments/image.png"))).toBe(true);
  await expect(move({ from: "attachments/image.png", to: "images" })).rejects.toThrow("exists already");
});

test("links are never opened with the owner's access from a Teams chat", () => {
  const names = (screen: "chat" | "teams") => screenAgent(screen).tools({ conversationId: "c", userId: 1, scope: {}, capabilities: { dax: true, gif: true, excel: true, powerpoint: true, powerbi: true, files: true } }).map((t) => t.name);
  expect(names("chat")).toContain("open_sharepoint_link");
  expect(names("teams")).not.toContain("open_sharepoint_link");
});
