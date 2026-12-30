/** The Library from the command line (a sandbox): find an item in Power BI, add it by its link, read it again. In the app, the user does it on the Library's screen. */
import { z } from "zod";
import { datasetUrl, parseLink, reportUrl } from "@shared/links";
import { row } from "@server/db";
import { allowedSql, type ItemKind } from "@server/library/access";
import { addDataset, refreshDataset } from "@server/library/datasets";
import { addReport, readReport } from "@server/library/reports";
import { addResource, refreshResource } from "@server/library/resources";
import { datasetCatalog, reportCatalog } from "@server/pbi/catalog";
import { tool } from "../tool";

export const findPowerBi = tool({
  name: "find_powerbi",
  description: "Find reports and semantic models the user can open in Power BI (all their workspaces and apps), also those not in the Library, with their link (library_add adds them).",
  args: z.object({ search: z.string().describe("Words of the name or of the workspace."), kind: z.enum(["report", "dataset"]).optional() }),
  async run(a) {
    const words = a.search.toLowerCase().split(/\s+/).filter(Boolean);
    const match = (x: { name: string; workspace: string }) => words.every((w) => `${x.name} ${x.workspace}`.toLowerCase().includes(w));
    const [reports, models] = await Promise.all([a.kind === "dataset" ? [] : reportCatalog(), a.kind === "report" ? [] : datasetCatalog()]);
    const lines = [...reports.filter(match).map((r) => `report | ${r.name} | ${r.workspace} | ${reportUrl(r)}`), ...models.filter(match).map((d) => `dataset | ${d.name} | ${d.workspace} | ${datasetUrl(d)}`)];
    return lines.length ? `${lines.slice(0, 60).join("\n")}${lines.length > 60 ? `\n(+${lines.length - 60}: more words)` : ""}` : "Nothing with these words.";
  },
});

export const libraryAdd = tool({
  name: "library_add",
  description: "Add an item to the Library by its link: a Power BI report (its model is added too), a semantic model, a SharePoint / OneDrive document or folder, a Confluence page. It is read at once and its files appear in documentation/.",
  args: z.object({ link: z.string(), description: z.string().optional().describe("What it is for.") }),
  changes: true,
  async run(a, ctx) {
    await ctx.approve({ kind: "action", title: "Add this to the app's Library?", detail: a.link });
    ctx.status("Reading it…");
    const l = parseLink(a.link);
    const o = { description: a.description };
    if (l?.report) return `Added: report ${await addReport(a.link, o)}.`;
    if (l?.dataset) return `Added: dataset ${await addDataset(a.link, o)}.`;
    return `Added: resource ${(await addResource(a.link, o)).join(", ")}.`;
  },
});

export const libraryRefresh = tool({
  name: "library_refresh",
  description: "Read an item of the Library again from its source (a model's tables and measures, a report's pages and visuals, a document's text), when it changed there. It never refreshes the model's data.",
  args: z.object({ kind: z.enum(["report", "dataset", "resource"]), id: z.number().int() }),
  changes: true,
  async run(a, ctx) {
    const kind: ItemKind = a.kind;
    const r = row<{ name: string }>(`SELECT name FROM ${kind} WHERE id = ? AND (public = 1 OR owner_id = ?)${kind === "report" ? " AND kind = 'library'" : ""}${allowedSql(kind)}`, a.id, ctx.userId);
    if (!r) throw new Error(`No ${kind} ${a.id} in the library.`);
    ctx.status(`Reading ${r.name} again…`);
    await (kind === "dataset" ? refreshDataset(a.id) : kind === "report" ? readReport(a.id) : refreshResource(a.id, true));
    return `Read again: ${kind} ${a.id} "${r.name}".`;
  },
});

export const LIBRARY_TOOLS = [findPowerBi, libraryAdd, libraryRefresh];
