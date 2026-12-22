/**
 * An analysis is an `.mdx` file: markdown with a fixed set of components (no import, no code: the same look for every
 * analysis), each table, figure or chart naming a `<Query>` of the page, computed again each time the page opens.
 * This file reads the text into nodes and queries (the screen, the checks and the Excel export share it).
 *
 *   <Query name="sales" model="12" group="'Date'[Month]" values="Revenue = [Sales Amount]" filters="'Date'[Year] in 2025, 2026" />
 *   <Query name="top" file="data/clients.csv"> SELECT region, sum(amount) AS total FROM data GROUP BY region </Query>
 *   <KPI query="sales" value="Revenue" /> <Table query="sales" /> <Chart type="bar" query="sales" x="Month" y="Revenue" />
 */
export type Props = Record<string, unknown>;
export type MdxNode = { type: "markdown"; text: string } | { type: "component"; name: string; props: Props; children: MdxNode[]; body: string; line: number };

/** The components and their attributes (`!`: required), as given to the assistant and checked. */
export const COMPONENTS: Record<string, { about: string; props: Record<string, string>; children?: boolean }> = {
  Query: { about: "Data of the page (draws nothing). On a semantic model: `model` (dataset id, name or Power BI id) with group / values / filters / sort / top / totals (stays connected to Power BI in the Excel download), or a DAX query between the tags (EVALUATE …). On files of the project: `file` (path; \"path#Sheet\" for an Excel sheet; several separated by commas) with a SQL SELECT between the tags — the first file is the table `data`, each is also named after its file — or group / values / filters.", children: true,
    props: { name: "! unique name", model: "", file: "", group: "columns, comma separated, optionally named: Month = 'Date'[Month]", values: "measures or aggregates: Revenue = [Sales Amount], Units = Sum('Sales'[Quantity]) (SQL on a file: Total = sum(amount))", filters: "\"'Date'[Year] in 2025, 2026; 'Store'[Region] = EMEA\", or a list [{field, operator, values}]", sort: "column name, asc or desc", top: "number of rows", totals: "a total row" } },
  KPI: { about: "A key figure (of the query's first row, or `row`), with a comparison.", props: { query: "!", value: "! column", label: "", format: "", row: "row number (1 = first)", compare: "column of the reference value (shows the change in %)", delta: "column already holding the change (ratio)", good: "\"up\" (default) or \"down\": which way is good", note: "" } },
  Table: { about: "The query's rows.", props: { query: "!", title: "", columns: "shown columns, in order", formats: "{\"Revenue\": \"#,##0\"}", conditional: "[{column, rule: greater|less|between|equal|text|color_scale|data_bar, value, value2, fill, color, bold}]", rows: "rows shown before \"show all\" (default 200)" } },
  Pivot: { about: "The query's rows with one column's values as headers.", props: { query: "!", title: "", rows: "! columns kept on the left", columns: "! column whose values become the headers", values: "! value columns", formats: "", totals: "adds sums (only for figures that add up)" } },
  Chart: { about: "A chart of the query.", props: { type: "! bar, line, area, pie, scatter", query: "!", x: "! column of the categories (scatter: a number)", y: "! value column(s), same unit", series: "column whose values make the series", title: "", format: "", stacked: "bar / area", horizontal: "bar: categories on the left (long names)", height: "pixels, default 280", labels: "values written on the marks" } },
  PowerBI: { about: "A live report page or visual.", props: { report: "! Power BI link of the report (report.url) or report.id", page: "page name or display name", visual: "one visual's name", filters: "as in Query", height: "pixels, default 420", title: "" } },
  Row: { about: "Its components side by side (KPIs, two charts…).", children: true, props: {} },
  Tabs: { about: "Tabs: contains <Tab title=\"…\">.", children: true, props: {} },
  Tab: { about: "One tab.", children: true, props: { title: "!" } },
  Callout: { about: "A highlighted remark (markdown inside).", children: true, props: { type: "info, success, warning, danger or insight", title: "" } },
};

export class MdxError extends Error {
  constructor(message: string, readonly line: number) {
    super(`line ${line}: ${message}`);
  }
}

const entity = (s: string) => s.replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");

/** Reads the text; throws MdxError where it cannot be read. */
export function parseMdx(source: string): MdxNode[] {
  // An opening front matter block is not part of the page.
  const front = source.match(/^\uFEFF?---\r?\n[\s\S]*?\r?\n---\r?\n/)?.[0] ?? "";
  const s = source;
  let i = front.length;
  const lineAt = (at: number) => s.slice(0, at).split("\n").length;
  const fail = (m: string, at = i): never => {
    throw new MdxError(m, lineAt(at));
  };

  /** `{…}` from its opening brace: the text inside (strings and nested braces respected). */
  const braces = () => {
    const start = i;
    let depth = 0;
    for (; i < s.length; i++) {
      const c = s[i];
      if (c === '"' || c === "'") {
        for (i++; i < s.length && s[i] !== c; i++) if (s[i] === "\\") i++;
      } else if (c === "{") depth++;
      else if (c === "}" && --depth === 0) return s.slice(start + 1, i++);
    }
    return fail("a { is never closed", start);
  };

  const value = (text: string, at: number): unknown => {
    const t = text.trim();
    try {
      return JSON.parse(t);
    } catch {
      // As JavaScript writes it: unquoted keys, single quotes, a trailing comma.
      try {
        const strings: string[] = [];
        const bare = t.replace(/"(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*'|`[^`]*`/g, (m) => `\u0000${strings.push(m[0] === '"' ? m : JSON.stringify(m.slice(1, -1).replace(/\\'/g, "'"))) - 1}\u0000`);
        return JSON.parse(bare.replace(/([{,]\s*)([A-Za-z_$][\w$]*)\s*:/g, '$1"$2":').replace(/,\s*([}\]])/g, "$1").replace(/\u0000(\d+)\u0000/g, (_, n) => strings[Number(n)]));
      } catch {
        return fail(`{${t.slice(0, 60)}} is not a value (JSON: a text, a number, a list, an object; no code)`, at);
      }
    }
  };

  const attributes = (tag: string): { props: Props; closed: boolean } => {
    const props: Props = {};
    for (;;) {
      while (/\s/.test(s[i] ?? "")) i++;
      if (i >= s.length) fail(`<${tag} is never closed`);
      if (s.startsWith("/>", i)) return (i += 2), { props, closed: true };
      if (s[i] === ">") return i++, { props, closed: false };
      const m = /^[A-Za-z_][\w-]*/.exec(s.slice(i, i + 80));
      if (!m) fail(`<${tag}>: "${s.slice(i, i + 12).split("\n")[0]}" is not an attribute (inside a "…" value, write " as &quot; or use {…})`);
      const name = m![0];
      i += name.length;
      if (s[i] !== "=") {
        props[name] = true;
        continue;
      }
      i++;
      const at = i;
      if (s[i] === "{") props[name] = value(braces(), at);
      else if (s[i] === '"' || s[i] === "'") {
        const end = s.indexOf(s[i], i + 1);
        if (end < 0) fail(`<${tag} ${name}>: the text is never closed`);
        props[name] = entity(s.slice(i + 1, end));
        i = end + 1;
      } else fail(`<${tag} ${name}=…>: a value is written "…" or {…}`);
    }
  };

  const nodes = (parent?: { name: string; at: number }): MdxNode[] => {
    const out: MdxNode[] = [];
    let text = "";
    let fence = "";
    const flush = () => {
      if (text.trim()) out.push({ type: "markdown", text: text.replace(/^\n+|\s+$/g, "") });
      text = "";
    };
    while (i < s.length) {
      const startOfLine = i === 0 || s[i - 1] === "\n";
      if (startOfLine) {
        const f = /^[ \t]*(```+|~~~+)/.exec(s.slice(i, i + 40))?.[1];
        if (f && (!fence || f.startsWith(fence))) fence = fence ? "" : f;
      }
      if (fence) {
        text += s[i++];
        continue;
      }
      if (s[i] === "`") {
        // An inline code span is text.
        const end = s.indexOf("`", i + 1);
        if (end > 0 && !s.slice(i, end).includes("\n")) {
          text += s.slice(i, end + 1);
          i = end + 1;
          continue;
        }
      }
      if (s.startsWith("{/*", i) || s.startsWith("<!--", i)) {
        const close = s[i] === "{" ? "*/}" : "-->";
        const end = s.indexOf(close, i);
        i = end < 0 ? s.length : end + close.length;
        continue;
      }
      if (s.startsWith("</", i) && /[A-Z]/.test(s[i + 2] ?? "")) {
        const name = /^<\/([A-Za-z]\w*)\s*>/.exec(s.slice(i, i + 60));
        if (!name) fail("a closing tag is not well written");
        if (!parent || parent.name !== name![1]) fail(`</${name![1]}> closes nothing${parent ? ` (<${parent.name}> is open)` : ""}`);
        i += name![0].length;
        flush();
        return out;
      }
      if (s[i] === "<" && /[A-Z]/.test(s[i + 1] ?? "")) {
        const at = i;
        const name = /^<([A-Za-z]\w*)/.exec(s.slice(i, i + 60))![1];
        const known = COMPONENTS[name];
        if (!known) fail(`<${name}> is not a component (${Object.keys(COMPONENTS).join(", ")})`);
        i += name.length + 1;
        const { props, closed } = attributes(name);
        flush();
        const node: MdxNode = { type: "component", name, props, children: [], body: "", line: lineAt(at) };
        if (!closed) {
          if (name === "Query") {
            const end = s.indexOf("</Query>", i);
            if (end < 0) fail("<Query> is never closed (</Query>)", at);
            node.body = s.slice(i, end).replace(/^\s*```\w*\s*\n|\n?\s*```\s*$/g, "").trim();
            i = end + 8;
          } else node.children = nodes({ name, at });
        }
        out.push(node);
        continue;
      }
      text += s[i++];
    }
    if (parent) fail(`<${parent.name}> is never closed (</${parent.name}>, or />)`, parent.at);
    flush();
    return out;
  };
  return nodes();
}

/** Every component of the page, in order, inside the others too. */
export const components = (nodes: MdxNode[]): Extract<MdxNode, { type: "component" }>[] => nodes.flatMap((n) => (n.type === "component" ? [n, ...components(n.children)] : []));

/** A list written as text: cut at the commas outside brackets, parentheses and quotes. */
export function splitList(v: unknown, separator = ","): string[] {
  if (v === undefined || v === null || v === "" || v === true) return [];
  if (Array.isArray(v)) return v.map(String);
  const out: string[] = [];
  let cur = "";
  let depth = 0;
  let quote = "";
  for (const c of String(v)) {
    if (quote) quote = c === quote ? "" : quote;
    else if (c === "'" || c === '"') quote = c;
    else if ("([{".includes(c)) depth++;
    else if (")]}".includes(c)) depth--;
    if (c === separator && !quote && depth <= 0) out.push(cur), (cur = "");
    else cur += c;
  }
  return [...out, cur].map((x) => x.trim()).filter(Boolean);
}

export type QueryColumn = { name: string; kind: "group" | "value"; expression: string };
export type QueryFilter = { field: string; operator: string; values: unknown[] };
export type QuerySpec = { name: string; model?: string; files: string[]; body: string; columns: QueryColumn[]; filters: QueryFilter[]; sort?: string; top?: number; totals: boolean };

const column = (kind: QueryColumn["kind"]) => (text: string): QueryColumn => {
  // "Revenue = [Sales]": a name before the first = that is not inside the expression.
  const named = text.match(/^\s*("[^"]+"|[^=\[\]()'"]+?)\s*=\s*([\s\S]+)$/);
  const expression = (named ? named[2] : text).trim();
  const name = named ? named[1].replace(/^"|"$/g, "") : (expression.match(/\[([^\]]+)\]\s*\)?$/)?.[1] ?? expression.replace(/^"|"$/g, ""));
  return { name, kind, expression };
};

const scalar = (t: string): unknown => {
  const x = t.trim().replace(/^(["'])([\s\S]*)\1$/, "$2");
  if (x !== t.trim()) return x;
  return /^-?\d+(\.\d+)?$/.test(x) ? Number(x) : x === "true" ? true : x === "false" ? false : x;
};
const OPERATORS = ["is not blank", "is blank", "not in", "in", "between", "contains", "<>", ">=", "<=", "=", ">", "<"];

/** Filters given as a list, or as text: 'T'[C] in a, b; 'T'[D] between 1, 5. */
export function parseFilters(v: unknown): QueryFilter[] {
  if (!v) return [];
  if (Array.isArray(v)) return v.map((f) => ({ field: String((f as any).field ?? ""), operator: String((f as any).operator ?? "in"), values: Array.isArray((f as any).values) ? (f as any).values : (f as any).values === undefined ? ((f as any).value === undefined ? [] : [(f as any).value]) : [(f as any).values] }));
  return splitList(v, ";").map((text) => {
    const field = /^(?:'(?:[^']|'')+'|[^\s\[]+)?\[[^\]]+\]|^"[^"]+"|^[\w.]+/.exec(text)?.[0];
    const rest = field ? text.slice(field.length).trim() : "";
    const operator = OPERATORS.find((o) => rest.toLowerCase().startsWith(o));
    if (!field || !operator) throw new Error(`filter "${text}": write it as 'Table'[Column] in a, b (operators: ${OPERATORS.join(", ")})`);
    return { field, operator, values: splitList(rest.slice(operator.length).replace(/^\s*[({]([\s\S]*)[)}]\s*$/, "$1")).map(scalar) };
  });
}

export function querySpec(node: Extract<MdxNode, { type: "component" }>): QuerySpec {
  const p = node.props;
  if (typeof p.name !== "string" || !p.name) throw new Error("<Query> needs a name");
  const files = splitList(p.file ?? p.files);
  const model = p.model ?? p.dataset;
  if (!files.length && model === undefined) throw new Error(`<Query name="${p.name}"> needs model="…" (a semantic model) or file="…" (a CSV or Excel file of the project)`);
  const spec: QuerySpec = {
    name: p.name,
    ...(model !== undefined && !files.length ? { model: String(model) } : {}),
    files,
    body: node.body,
    columns: node.body ? [] : [...splitList(p.group).map(column("group")), ...splitList(p.values).map(column("value"))],
    filters: node.body ? [] : parseFilters(p.filters),
    ...(p.sort ? { sort: String(p.sort) } : {}),
    ...(p.top ? { top: Number(p.top) } : {}),
    totals: p.totals === true || p.totals === "true",
  };
  if (!spec.body && !spec.columns.length) throw new Error(`<Query name="${p.name}"> needs group and values, or a query between its tags`);
  return spec;
}

/** What is wrong in a page, without its data: components, required attributes, queries named. */
export function checkMdx(source: string): { nodes: MdxNode[]; queries: QuerySpec[]; errors: string[] } {
  let nodes: MdxNode[];
  try {
    nodes = parseMdx(source);
  } catch (e) {
    return { nodes: [], queries: [], errors: [(e as Error).message] };
  }
  const errors: string[] = [];
  const queries: QuerySpec[] = [];
  const all = components(nodes);
  for (const n of all.filter((x) => x.name === "Query"))
    try {
      const q = querySpec(n);
      if (queries.some((x) => x.name === q.name)) throw new Error(`two queries are named "${q.name}"`);
      queries.push(q);
    } catch (e) {
      errors.push(`line ${n.line}: ${(e as Error).message}`);
    }
  for (const n of all) {
    const c = COMPONENTS[n.name];
    for (const [k, about] of Object.entries(c.props)) if (about.startsWith("!") && n.name !== "Query" && n.props[k] === undefined) errors.push(`line ${n.line}: <${n.name}> needs ${k}`);
    if (n.props.query !== undefined && !all.some((x) => x.name === "Query" && x.props.name === n.props.query)) errors.push(`line ${n.line}: <${n.name}> no query "${n.props.query}"`);
    if (n.name === "Chart" && n.props.type !== undefined && !["bar", "line", "area", "pie", "scatter"].includes(String(n.props.type))) errors.push(`line ${n.line}: <Chart type="${n.props.type}">: bar, line, area, pie or scatter`);
  }
  return { nodes, queries, errors };
}

/** The columns a component names (checked against the query's result). */
export function columnsNamed(n: Extract<MdxNode, { type: "component" }>): string[] {
  const p = n.props;
  const list = { KPI: [p.value, p.compare, p.delta], Table: splitList(p.columns), Pivot: [...splitList(p.rows), p.columns, ...splitList(p.values)], Chart: [p.x, ...splitList(p.y), p.series] }[n.name] ?? [];
  return (list as unknown[]).filter((x) => x !== undefined && x !== "").map(String);
}

/** The same column name whatever the case and the brackets. */
export const sameColumn = (a: string, b: string) => a.replace(/^\[|\]$/g, "").toLowerCase() === b.replace(/^\[|\]$/g, "").toLowerCase();

export type QueryData = { name: string; source: string; columns: { name: string; kind: "group" | "value" }[]; rows: unknown[][]; total?: unknown[]; query: string; truncated?: number; ms: number };
/** A conditional format of a table's column. */
export type Conditional = { column: string; rule: "greater" | "less" | "between" | "equal" | "text" | "color_scale" | "data_bar"; value?: string | number; value2?: string | number; fill?: string; color?: string; bold?: boolean };
