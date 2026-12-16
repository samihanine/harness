/** Confluence pages as documents: links of every shape, the title as name, markdown, refresh, and an error when not set up. */
import { afterAll, expect, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const dir = await mkdtemp(join(tmpdir(), "assistant-confluence-"));
process.env.HUB_DATA_DIR = dir;
process.env.HUB_DB = join(dir, "test.db");
for (const k of ["CONFLUENCE_API_URL", "CONFLUENCE_EMAIL", "CONFLUENCE_API_KEY"]) delete process.env[k];

let version = 3;
const seen: string[] = [];
const server = Bun.serve({
  port: 0,
  fetch(req) {
    const u = new URL(req.url);
    seen.push(`${req.headers.get("authorization")?.split(" ")[0]} ${u.pathname}${u.search}`);
    if (u.pathname === "/wiki/rest/api/content" && u.searchParams.get("title") === "Sales guide") return Response.json({ results: [{ id: "956713432" }] });
    if (u.pathname === "/wiki/rest/api/content/956713432")
      return Response.json({
        id: "956713432",
        title: "Sales guide",
        version: { number: version, when: `2026-12-0${version}T10:00:00Z` },
        body: { storage: { value: "<h1>Targets</h1><p>Sales &amp; <strong>margin</strong>&nbsp;up.</p><ul><li>One</li><li>Two</li></ul><table><tbody><tr><th>Region</th><th>Goal</th></tr><tr><td>EU</td><td>12</td></tr></tbody></table><ac:structured-macro ac:name=\"code\"><ac:plain-text-body><![CDATA[x < 1]]></ac:plain-text-body></ac:structured-macro>" } },
        _links: { base: "https://acme.atlassian.net/wiki", webui: "/spaces/S/pages/956713432/Sales+guide" },
      });
    if (u.pathname === "/wiki/rest/api/user/current") return Response.json({ displayName: "Sami" });
    return new Response("nope", { status: 404 });
  },
});
afterAll(async () => (server.stop(true), await rm(dir, { recursive: true, force: true })));

const { asUser, row, run } = await import("../../server/db");
const { addResource, refreshResource } = await import("../../server/library/resources");
const { tinyId, pageIdOf, testConfluence } = await import("../../server/library/confluence");
const { updateSettings } = await import("../../server/settings");
run("INSERT INTO user (id, account, name) VALUES (1, 'a', 'A')");

test("a short link's code is the page id", () => {
  expect(tinyId("2EkGOQ")).toBe("956713432");
});

test("not set up: adding a Confluence page fails and nothing is added", async () => {
  await expect(asUser(1, () => addResource("https://acme.atlassian.net/wiki/x/2EkGOQ"))).rejects.toThrow("Confluence is not set up");
  expect(row<{ n: number }>("SELECT count(*) AS n FROM resource")!.n).toBe(0);
});

test("set up: every link shape reads the page, named by its title, as markdown; refreshed when it changed", async () => {
  const base = `http://127.0.0.1:${server.port}/wiki`;
  await updateSettings({ confluence: { url: base, email: "me@acme.com", key: "token" } });
  expect(await testConfluence()).toContain("Sami");
  for (const link of [`${base}/x/2EkGOQ`, `${base}/spaces/S/pages/956713432/Sales+guide`, `${base}/pages/viewpage.action?pageId=956713432`]) expect(await pageIdOf(link)).toBe("956713432");
  expect(await asUser(1, () => pageIdOf(`${base}/display/S/Sales+guide`))).toBe("956713432");

  const [id] = await asUser(1, () => addResource(`${base}/x/2EkGOQ`));
  const r = row<{ name: string; type: string; markdown: string; url: string }>("SELECT name, type, markdown, url FROM resource WHERE id = ?", id)!;
  expect(r.name).toBe("Sales guide");
  expect(r.type).toBe("confluence");
  expect(r.url).toBe("https://acme.atlassian.net/wiki/spaces/S/pages/956713432/Sales+guide");
  expect(r.markdown).toContain("# Targets");
  expect(r.markdown).toContain("Sales & **margin**");
  expect(r.markdown).toContain("- One\n- Two");
  expect(r.markdown).toContain("| Region | Goal |");
  expect(r.markdown).toContain("x < 1");
  expect(seen.some((s) => s.startsWith("Basic"))).toBe(true);
  // The same page again: the same row.
  expect(await asUser(1, () => addResource(`${base}/pages/viewpage.action?pageId=956713432`))).toEqual([id]);
  version = 4;
  await asUser(1, () => refreshResource(id));
  expect(row<{ modified_at: string }>("SELECT modified_at FROM resource WHERE id = ?", id)!.modified_at).toContain("2026-12-04");
});
