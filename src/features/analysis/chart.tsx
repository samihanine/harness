/**
 * The charts of an analysis: one look for all — series colors in a fixed order (past eight: "Other"), one y axis,
 * thin marks, a light grid, the values on hover, a legend from two series on. The figures are also there as a table.
 */
import { useMemo } from "react";
import { Area, AreaChart, Bar, BarChart, CartesianGrid, Cell, LabelList, Legend, Line, LineChart, Pie, PieChart, ResponsiveContainer, Scatter, ScatterChart, Tooltip, XAxis, YAxis } from "recharts";
import { sameColumn, splitList, type Props, type QueryData } from "@shared/mdx";
import { formatValue, shortNumber } from "./format";

const MAX_SERIES = 8;
const color = (i: number) => `var(--series-${(i % MAX_SERIES) + 1})`;
const truthy = (v: unknown) => v === true || v === "true";
export const columnIndex = (d: QueryData, name: unknown) => d.columns.findIndex((c) => sameColumn(c.name, String(name)));
const need = (d: QueryData, name: unknown) => {
  const i = columnIndex(d, name);
  if (i < 0) throw new Error(`No column "${name}" in the query "${d.name}" (${d.columns.map((c) => c.name).join(", ")})`);
  return i;
};

/** The chart's data: a line per category, a key per series (`s0`, `s1`…: names may hold dots). */
export function chartData(d: QueryData, p: Props) {
  const x = need(d, p.x);
  const ys = splitList(p.y).map((y) => need(d, y));
  if (!ys.length) throw new Error("y: which column?");
  const by = p.series === undefined || p.series === "" ? undefined : need(d, p.series);
  const label = (v: unknown) => (v === null || v === undefined || v === "" ? "(blank)" : formatValue(v));
  let names: string[];
  if (by === undefined) names = ys.map((i) => d.columns[i].name);
  else {
    // The biggest series keep their name, the others are summed.
    const sums = new Map<string, number>();
    for (const r of d.rows) sums.set(label(r[by]), (sums.get(label(r[by])) ?? 0) + Math.abs(Number(r[ys[0]]) || 0));
    const all = [...sums.keys()];
    const kept = all.length > MAX_SERIES ? new Set([...sums].sort((a, b) => b[1] - a[1]).slice(0, MAX_SERIES - 1).map(([k]) => k)) : new Set(all);
    names = all.filter((k) => kept.has(k)).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    if (kept.size < all.length) names.push("Other");
  }
  names = names.slice(0, MAX_SERIES);
  const lines = new Map<string, Record<string, unknown>>();
  for (const r of d.rows) {
    const k = label(r[x]);
    const line = lines.get(k) ?? { x: k };
    lines.set(k, line);
    if (by === undefined) ys.slice(0, MAX_SERIES).forEach((i, n) => (line[`s${n}`] = r[i] === null ? null : Number(r[i])));
    else {
      const at = names.indexOf(label(r[by]));
      const key = `s${at < 0 ? names.length - 1 : at}`;
      line[key] = (Number(line[key]) || 0) + (Number(r[ys[0]]) || 0);
    }
  }
  return { rows: [...lines.values()], names };
}

const axis = { tickLine: false, axisLine: false, tick: { fill: "var(--muted-foreground)", fontSize: 11.5 } } as const;
const tooltip = (format?: string) => ({
  contentStyle: { background: "var(--popover)", border: "1px solid var(--border)", borderRadius: 12, fontSize: 12.5, color: "var(--popover-foreground)", boxShadow: "0 4px 16px rgba(0,0,0,.08)" },
  itemStyle: { color: "var(--popover-foreground)", padding: "1px 0" },
  labelStyle: { color: "var(--muted-foreground)", marginBottom: 2 },
  // The color is a mark beside the text, never the text itself.
  formatter: (v: unknown, name: unknown) => [formatValue(typeof v === "string" ? Number(v) : v, format), String(name)] as [string, string],
});
const legend = { iconType: "circle" as const, iconSize: 8, wrapperStyle: { fontSize: 12.5, paddingTop: 8 }, formatter: (v: unknown) => <span style={{ color: "var(--foreground)" }}>{String(v)}</span> };

export function ChartView({ data, props: p }: { data: QueryData; props: Props }) {
  const type = String(p.type);
  const height = Math.max(120, Math.min(1200, Number(p.height) || 280));
  const format = p.format ? String(p.format) : undefined;
  const made = useMemo(() => (type === "scatter" ? undefined : chartData(data, p)), [data, p, type]);
  if (type === "scatter") return <ScatterView data={data} props={p} height={height} format={format} />;
  const { rows, names } = made!;
  if (!rows.length) return <div className="flex items-center justify-center text-[13px] text-muted-foreground" style={{ height }}>No rows.</div>;
  const many = names.length > 1;
  const labels = truthy(p.labels);
  const stacked = truthy(p.stacked) && many;
  const written = (v: unknown) => (v === null || v === undefined ? "" : format ? formatValue(Number(v), format) : shortNumber(Number(v)));
  const ink = { fill: "var(--foreground)", fontSize: 11.5 };
  const ticks = (v: number) => shortNumber(v, format);

  if (type === "pie") {
    // Shares of a whole: at most eight slices.
    const sorted = rows.map((r) => ({ name: String(r.x), value: Number(r.s0) || 0 })).filter((r) => r.value > 0).sort((a, b) => b.value - a.value);
    const slices = sorted.length > MAX_SERIES ? [...sorted.slice(0, MAX_SERIES - 1), { name: "Other", value: sorted.slice(MAX_SERIES - 1).reduce((a, r) => a + r.value, 0) }] : sorted;
    const total = slices.reduce((a, r) => a + r.value, 0) || 1;
    return (
      <ResponsiveContainer width="100%" height={height}>
        <PieChart>
          <Pie data={slices} dataKey="value" nameKey="name" innerRadius="55%" outerRadius="85%" stroke="var(--card)" strokeWidth={2} isAnimationActive={false} label={labels ? ({ value }) => `${((Number(value) / total) * 100).toFixed(0)}%` : undefined} labelLine={false}>
            {slices.map((_, i) => <Cell key={i} fill={color(i)} />)}
          </Pie>
          <Tooltip {...tooltip(format)} formatter={(v, name) => [`${formatValue(Number(v), format)} (${((Number(v) / total) * 100).toFixed(1)}%)`, String(name)]} />
          <Legend {...legend} />
        </PieChart>
      </ResponsiveContainer>
    );
  }
  const margin = { top: labels ? 20 : 8, right: 16, bottom: 0, left: 4 };
  if (type === "bar" && truthy(p.horizontal)) {
    // Long names on the left; tall enough for each bar to be read.
    const longest = Math.max(...rows.map((r) => String(r.x).length));
    const tall = p.height ? height : Math.max(height, rows.length * (many && !stacked ? names.length * 14 + 12 : 26) + 40);
    return (
      <ResponsiveContainer width="100%" height={tall}>
        <BarChart data={rows} layout="vertical" margin={{ ...margin, right: labels ? 64 : 16 }} barGap={2} barCategoryGap="25%">
          <CartesianGrid horizontal={false} stroke="var(--border)" />
          <XAxis type="number" {...axis} tickFormatter={ticks} />
          <YAxis type="category" dataKey="x" {...axis} width={Math.min(220, 14 + longest * 6.6)} interval={0} />
          <Tooltip {...tooltip(format)} cursor={{ fill: "var(--muted)" }} />
          {many && <Legend {...legend} />}
          {names.map((n, i) => (
            <Bar key={n} dataKey={`s${i}`} name={n} fill={color(i)} stackId={stacked ? "a" : undefined} maxBarSize={22} radius={!stacked || i === names.length - 1 ? [0, 4, 4, 0] : 0} stroke={stacked ? "var(--card)" : undefined} strokeWidth={stacked ? 1 : 0} isAnimationActive={false}>
              {labels && !stacked && <LabelList dataKey={`s${i}`} position="right" formatter={written} {...ink} />}
            </Bar>
          ))}
        </BarChart>
      </ResponsiveContainer>
    );
  }
  const frame = (
    <>
      <CartesianGrid vertical={false} stroke="var(--border)" />
      <XAxis dataKey="x" {...axis} minTickGap={12} />
      <YAxis {...axis} width={56} tickFormatter={ticks} />
      <Tooltip {...tooltip(format)} cursor={type === "bar" ? { fill: "var(--muted)" } : { stroke: "var(--muted-foreground)", strokeWidth: 1 }} />
      {many && <Legend {...legend} />}
    </>
  );
  return (
    <ResponsiveContainer width="100%" height={height}>
      {type === "line" ? (
        <LineChart data={rows} margin={margin}>
          {frame}
          {names.map((n, i) => (
            <Line key={n} dataKey={`s${i}`} name={n} stroke={color(i)} strokeWidth={2} dot={rows.length === 1 ? { r: 4, fill: color(i) } : false} activeDot={{ r: 5, stroke: "var(--card)", strokeWidth: 2 }} connectNulls isAnimationActive={false}>
              {labels && <LabelList dataKey={`s${i}`} position="top" formatter={written} {...ink} />}
            </Line>
          ))}
        </LineChart>
      ) : type === "area" ? (
        <AreaChart data={rows} margin={margin}>
          {frame}
          {names.map((n, i) => <Area key={n} dataKey={`s${i}`} name={n} stroke={color(i)} strokeWidth={2} fill={color(i)} fillOpacity={stacked ? 0.55 : 0.12} stackId={stacked ? "a" : undefined} activeDot={{ r: 5, stroke: "var(--card)", strokeWidth: 2 }} connectNulls isAnimationActive={false} />)}
        </AreaChart>
      ) : (
        <BarChart data={rows} margin={margin} barGap={2} barCategoryGap="25%">
          {frame}
          {names.map((n, i) => (
            <Bar key={n} dataKey={`s${i}`} name={n} fill={color(i)} stackId={stacked ? "a" : undefined} maxBarSize={24} radius={!stacked || i === names.length - 1 ? [4, 4, 0, 0] : 0} stroke={stacked ? "var(--card)" : undefined} strokeWidth={stacked ? 1 : 0} isAnimationActive={false}>
              {labels && !stacked && <LabelList dataKey={`s${i}`} position="top" formatter={written} {...ink} />}
            </Bar>
          ))}
        </BarChart>
      )}
    </ResponsiveContainer>
  );
}

/** Two figures against each other: a point per row, three series at most (past that, colors on scattered points mix up). */
function ScatterView({ data, props: p, height, format }: { data: QueryData; props: Props; height: number; format?: string }) {
  const x = need(data, p.x), y = need(data, splitList(p.y)[0]);
  const by = p.series ? need(data, p.series) : undefined;
  const text = data.columns.findIndex((c, i) => i !== x && i !== y && c.kind === "group");
  const groups = new Map<string, { x: number; y: number; name: string }[]>();
  for (const r of data.rows) {
    if (r[x] === null || r[y] === null) continue;
    let k = by === undefined ? "all" : String(r[by] ?? "(blank)");
    if (!groups.has(k) && groups.size >= 3) k = "Other";
    groups.set(k, [...(groups.get(k) ?? []), { x: Number(r[x]), y: Number(r[y]), name: String(r[by ?? text] ?? "") }]);
  }
  const list = [...groups];
  return (
    <ResponsiveContainer width="100%" height={height}>
      <ScatterChart margin={{ top: 8, right: 16, bottom: 16, left: 4 }}>
        <CartesianGrid stroke="var(--border)" />
        <XAxis type="number" dataKey="x" name={data.columns[x].name} {...axis} tickFormatter={(v: number) => shortNumber(v)} label={{ value: data.columns[x].name, position: "insideBottom", offset: -10, fill: "var(--muted-foreground)", fontSize: 11.5 }} domain={["auto", "auto"]} />
        <YAxis type="number" dataKey="y" name={data.columns[y].name} {...axis} width={56} tickFormatter={(v: number) => shortNumber(v, format)} domain={["auto", "auto"]} />
        <Tooltip
          cursor={{ strokeDasharray: "3 3" }}
          content={({ payload }) => {
            const pt = payload?.[0]?.payload as { x: number; y: number; name: string } | undefined;
            return pt ? <div className="rounded-xl border bg-popover px-3 py-2 text-[12.5px] shadow-md">{pt.name && <div className="font-medium">{pt.name}</div>}<div>{data.columns[x].name}: {formatValue(pt.x)}</div><div>{data.columns[y].name}: {formatValue(pt.y, format)}</div></div> : null;
          }}
        />
        {list.length > 1 && <Legend {...legend} />}
        {list.map(([name, points], i) => <Scatter key={name} name={name} data={points} fill={name === "Other" ? "var(--muted-foreground)" : color(i)} stroke="var(--card)" strokeWidth={1.5} isAnimationActive={false} />)}
      </ScatterChart>
    </ResponsiveContainer>
  );
}
