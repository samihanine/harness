/**
 * The v3 UI on the database (no Microsoft call needed): the Library's tabs and grids, a presentation made and changed
 * by hand (slides, layouts), an analysis with a file imported and a table drawn like Power BI's, Settings' three tabs,
 * the empty Trainer / Builder / Messager. Run the app first (bun dev, signed in or on a throwaway HUB_DB with a user);
 * screenshots .local/v3-*.png.  bun scripts/checks/flow-v3.ts
 */
import { openApp, shot } from "./browser";

const BASE = process.env.APP ?? "http://localhost:3300";
const { ctx, page } = await openApp();
const go = async (path: string, wait = 1500) => (await page.goto(`${BASE}${path}`), await page.waitForTimeout(wait));
const api = (path: string, init?: { method?: string; body?: unknown }) =>
  page.evaluate(async ([p, i]) => {
    const r = await fetch(`/api${p}`, { method: i?.method ?? "GET", headers: { "Content-Type": "application/json" }, body: i?.body === undefined ? undefined : JSON.stringify(i.body) });
    const text = await r.text();
    if (!r.ok) throw new Error(`${p}: ${r.status} ${text}`);
    return text ? JSON.parse(text) : undefined;
  }, [path, init] as const);

await go("/");
await shot(page, "v3-home");

// Library: tables as grids.
await go("/library?tab=layout");
await shot(page, "v3-library-layouts");
await go("/library?tab=tables");
await page.getByRole("button", { name: "visual_role" }).click();
await page.waitForTimeout(800);
await shot(page, "v3-library-tables");

// Presenter: a presentation made by hand.
const presentationId = (await (await go("/presenter"), api("/db/presentation", { method: "POST", body: { title: "Check" } }))).id as number;
await go(`/presenter?item=${presentationId}`);
await page.getByRole("button", { name: /^Slide$/ }).click();
await page.waitForTimeout(1500);
const md = page.locator("textarea.font-mono").first();
await md.fill("# Revenue review\n\n- West grows the most\n- **12 %** more than last year");
await page.waitForTimeout(2500);
await shot(page, "v3-presenter-content");
await page.getByRole("button", { name: /Layouts/ }).click();
await page.waitForTimeout(2500);
await shot(page, "v3-presenter-layouts");

// Data Scientist: a file imported, a table on it.
await go("/scientist");
const analysisId = (await api("/db/analysis", { method: "POST", body: { title: "Check" } })).id as number;
const csv = "Region,Month,Revenue\nWest,2026-01,1200\nWest,2026-02,1500\nEast,2026-01,900\nEast,2026-02,700\nNorth,2026-01,400\n";
const file = await page.evaluate(async (text) => {
  const form = new FormData();
  form.append("file", new Blob([text], { type: "text/csv" }), "sales.csv");
  return (await fetch("/api/files", { method: "POST", body: form })).json();
}, csv);
const sourceId = await api(`/analyses/${analysisId}/import`, { method: "POST", body: { fileId: file.id } });
const table = await api("/db/analysis_table", { method: "POST", body: { analysis_id: analysisId, source_id: sourceId, name: "Revenue by region", totals: 1 } });
for (const [i, c] of [["Region", "group", "Region", null], ["Revenue", "value", "SUM(Revenue)", "#,##0 €"]].entries())
  await api("/db/analysis_column", { method: "POST", body: { analysis_id: analysisId, table_id: table.id, name: c[0], kind: c[1], expression: c[2], format: c[3], position: i } });
await api(`/db/analysis_table/${table.id}`, { method: "PATCH", body: { sort: "Revenue desc" } });
await api("/db/analysis_format", { method: "POST", body: { analysis_id: analysisId, table_id: table.id, column_name: "Revenue", rule: "data_bar", fill: "#638ec6" } });
await go(`/scientist?item=${analysisId}`, 2500);
await shot(page, "v3-scientist-table");
const xlsx = await page.evaluate(async (id) => (await fetch(`/api/analyses/${id}/xlsx`)).status, analysisId);
console.log(`Excel download: ${xlsx}`);

for (const tab of ["general", "ai", "powerbi"]) {
  await go(`/settings?tab=${tab}`);
  await shot(page, `v3-settings-${tab}`);
}
for (const s of ["trainer", "builder", "teams"]) {
  await go(`/${s}`, 2000);
  await shot(page, `v3-${s}`);
}
await ctx.close();
console.log("Screenshots: .local/v3-*.png");
