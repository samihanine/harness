/** Analyses as .mdx pages: live queries drawn with the app's components. */
import { COMPONENTS } from "@shared/mdx";

const doc = Object.entries(COMPONENTS)
  .map(([name, c]) => `- <${name}>${c.children ? "…</" + name + ">" : ""} ${c.about}${Object.keys(c.props).length ? ` Props: ${Object.entries(c.props).map(([p, d]) => `${p}${d.startsWith("!") ? "*" : ""}${d.replace(/^!\s*/, "") ? ` (${d.replace(/^!\s*/, "")})` : ""}`).join("; ")}.` : ""}`)
  .join("\n");

export const ANALYSIS = `# Analyses (.mdx)

An analysis is a markdown page with these components only (no import, no JavaScript, no HTML): each query is kept in the page and computed again when it is opened, so its figures stay alive; "Download Excel" gives the tables as formulas connected to Power BI.
${doc}
(* required. Values are texts in quotes, or {JSON} for lists and numbers. Formats as in Excel: "#,##0", "0.0%", "€#,##0.0,,\\"M\"".)

Example:
\`\`\`mdx
# Sales 2026

<Query name="total" model="Sales model" values="Revenue = [Sales Amount], LY = [Sales LY]" filters="'Date'[Year] = 2026" />
<Query name="by_month" model="Sales model" group="Month = 'Date'[Month]" values="Revenue = [Sales Amount]" filters="'Date'[Year] = 2026" />
<Query name="budget" file="Budget.xlsx#2026">
SELECT Country, sum(Amount) AS Budget FROM data GROUP BY 1 ORDER BY 2 DESC
</Query>

<Row>
<KPI query="total" value="Revenue" label="Revenue" compare="LY" format="#,##0,,\\" M€\"" />
</Row>

<Chart type="line" query="by_month" x="Month" y="Revenue" title="Revenue by month" format="#,##0" />

<Callout type="insight" title="What stands out">
**March** is the best month…
</Callout>

<Table query="budget" formats={{"Budget": "#,##0"}} />
\`\`\`
- Prefer group / values / filters to a full DAX query on a model (they stay connected in Excel); names from the Library, a complex measure tested with run_dax first. Files: query_files shows their columns.
- Good analyses: the answer first (key figures, one or two sentences), then few well-chosen charts (line: time; horizontal bar: ranking with long names; never more than ~8 series), tables for the detail, a remark where it helps the decision. One unit per chart. Totals only for figures that add up.
- After writing: check_analysis (errors, real figures), fix, and only then write the comments — from those figures.`;
