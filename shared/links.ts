/**
 * Power BI links → ids: the browser's address of a report or a model (a workspace's, an app's, "My workspace",
 * shared), an embed link (reportEmbed?reportId=…&groupId=…), or a bare id. Used by the app and the server.
 */
const GUID = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;

export type Link = { report?: string; dataset?: string; bare?: string; appId?: string; groupId?: string; visual?: string; page?: string };

export function parseLink(url: string): Link | undefined {
  const g = (re: RegExp) => url.match(re)?.[1]?.toLowerCase();
  const report = g(/(?:reports|rdlreports)\/([0-9a-f-]{36})/i) ?? g(/[?&]reportId=([0-9a-f-]{36})/i);
  const dataset = g(/(?:datasets|semanticmodels)\/([0-9a-f-]{36})/i) ?? g(/[?&]datasetId=([0-9a-f-]{36})/i);
  const appId = g(/apps\/([0-9a-f-]{36})/i) ?? g(/[?&]appId=([0-9a-f-]{36})/i);
  const groupId = g(/groups\/([0-9a-f-]{36})/i) ?? g(/[?&]groupId=([0-9a-f-]{36})/i);
  const bare = !report && !dataset && !appId && !groupId ? url.match(GUID)?.[0]?.toLowerCase() : undefined;
  // A report page and a visual: …/reports/<id>/<page>[/<visual>]
  const rest = url.match(/reports\/[0-9a-f-]{36}\/([^/?#]+)(?:\/([^/?#]+))?/i);
  return report || dataset || bare ? { report, dataset, bare, appId, groupId, ...(rest ? { page: rest[1], visual: rest[2] } : {}) } : undefined;
}

export const isPowerBiLink = (text: string) => /powerbi\.com/i.test(text) || GUID.test(text);

/** The address of a report or a model in Power BI, from its ids. */
export const reportUrl = (r: { id: string; groupId?: string; appId?: string }) => (r.appId ? `https://app.powerbi.com/groups/me/apps/${r.appId}/reports/${r.id}` : `https://app.powerbi.com/groups/${r.groupId ?? "me"}/reports/${r.id}`);
export const datasetUrl = (d: { id: string; groupId?: string }) => `https://app.powerbi.com/groups/${d.groupId ?? "me"}/datasets/${d.id}/details`;

/** A filter of a Power BI view on a slide (slide_visual_filter): on a column, an operator, values. */
export type ViewFilter = { table: string; column: string; operator: string; values: unknown[] };
const b64 = (s: string) => btoa(String.fromCharCode(...new TextEncoder().encode(s))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
const unb64 = (s: string) => new TextDecoder().decode(Uint8Array.from(atob(s.replace(/-/g, "+").replace(/_/g, "/")), (c) => c.charCodeAt(0)));
/** A view's link with its filters (`f=`, kept in the link: a picture and a live view are of the filtered page). */
export const withFilters = (url: string, filters: ViewFilter[]) => (filters.length ? `${url}${url.includes("?") ? "&" : "?"}f=${b64(JSON.stringify(filters))}` : url);
export function filtersOf(url: string): ViewFilter[] {
  const f = url.match(/[?&]f=([\w-]+)/)?.[1];
  if (!f) return [];
  try {
    return JSON.parse(unb64(f));
  } catch {
    return [];
  }
}
/** Power BI's filter objects (embed API) of a view's filters. */
export function pbiFilters(filters: ViewFilter[]): unknown[] {
  const op: Record<string, string> = { ">": "GreaterThan", ">=": "GreaterThanOrEqual", "<": "LessThan", "<=": "LessThanOrEqual", "=": "Is", "<>": "IsNot", contains: "Contains", "starts with": "StartsWith" };
  return filters.map((f) => {
    const target = { table: f.table, column: f.column };
    if (f.operator === "in" || f.operator === "not in") return { $schema: "http://powerbi.com/product/schema#basic", target, operator: f.operator === "in" ? "In" : "NotIn", values: f.values, filterType: 1 };
    const conditions = f.operator === "between" ? [{ operator: "GreaterThanOrEqual", value: f.values[0] }, { operator: "LessThanOrEqual", value: f.values[1] }] : [{ operator: op[f.operator] ?? "Is", value: f.values[0] }];
    return { $schema: "http://powerbi.com/product/schema#advanced", target, logicalOperator: "And", conditions, filterType: 0 };
  });
}
