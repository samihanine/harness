/** An analysis table computed and drawn like a Power BI table (the Data Scientist, the general chat's viewer). */
import { useEffect, useState } from "react";
import { CodeIcon, Loader2Icon, RefreshCwIcon } from "lucide-react";
import { ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { errorText, get } from "@/lib/api";
import { cn } from "@/lib/utils";

export type TableRow = { id: number; analysis_id: number; name: string; position: number; description: string | null };
type Format = { column_name: string; rule: string; value1: string | null; value2: string | null; fill: string | null; font_color: string | null; bold: number | null };
type Data = { table: TableRow; columns: { name: string; kind: string; format: string | null; width: number | null }[]; rows: unknown[][]; total?: unknown[]; formats: Format[]; query: string; truncated?: number; ms: number };

/** A value as its Excel-style format shows it (#,##0 / 0.0% / 0.00 € / dd/mm/yyyy…). */
export function formatValue(v: unknown, format: string | null) {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}/.test(v)) {
    const d = new Date(v);
    return Number.isNaN(d.getTime()) ? v : /h|m:s/i.test(format ?? "") ? d.toLocaleString() : d.toLocaleDateString();
  }
  const n = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" && !Number.isNaN(Number(v)) ? Number(v) : undefined;
  if (n === undefined) return String(v);
  const code = (format ?? "").split(";")[0];
  const number = code.match(/[#0,.]+/)?.[0];
  if (!number) return Number.isInteger(n) ? n.toLocaleString() : n.toLocaleString(undefined, { maximumFractionDigits: 2 });
  const decimals = number.split(".")[1]?.replace(/[^0]/g, "").length ?? 0;
  const percent = code.includes("%");
  const text = (percent ? n * 100 : n).toLocaleString(undefined, { minimumFractionDigits: decimals, maximumFractionDigits: decimals, useGrouping: number.includes(",") });
  const [before, after] = code.split(number);
  return `${before.replace(/["\\]/g, "")}${text}${(after ?? "").replace(/["\\]/g, "")}`;
}

/** The style of a cell from the table's conditional formats (scales and bars against the column's values). */
function cellStyle(v: unknown, column: string, formats: Format[], range: { min: number; max: number } | undefined): React.CSSProperties {
  const n = typeof v === "number" ? v : Number(v);
  const style: React.CSSProperties = {};
  for (const f of formats.filter((x) => x.column_name === column)) {
    const a = Number(f.value1);
    const b = Number(f.value2);
    const hit =
      f.rule === "greater" ? n > a :
      f.rule === "less" ? n < a :
      f.rule === "between" ? n >= a && n <= b :
      f.rule === "equal" ? String(v) === f.value1 || n === a :
      f.rule === "text" ? String(v ?? "").toLowerCase().includes((f.value1 ?? "").toLowerCase()) : false;
    if (hit) Object.assign(style, f.fill && { background: f.fill }, f.font_color && { color: f.font_color }, f.bold && { fontWeight: 600 });
    if ((f.rule === "color_scale" || f.rule === "data_bar") && range && Number.isFinite(n)) {
      const t = range.max === range.min ? 1 : (n - range.min) / (range.max - range.min);
      if (f.rule === "color_scale") style.background = `color-mix(in srgb, ${f.fill ?? "#63be7b"} ${Math.round(t * 85)}%, transparent)`;
      else style.backgroundImage = `linear-gradient(90deg, ${f.fill ?? "#638ec6"}55 ${Math.round(t * 100)}%, transparent ${Math.round(t * 100)}%)`;
    }
  }
  return style;
}

/** One table of the analysis, computed and drawn like a Power BI table (header, rows, total, conditional formats). */
export function TableView({ table, version }: { table: TableRow; version: unknown }) {
  const [data, setData] = useState<Data>();
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);
  const [showQuery, setShowQuery] = useState(false);
  const load = (fresh = false) => {
    setBusy(true);
    get<Data>(`/analysis-tables/${table.id}/data${fresh ? "?fresh=1" : ""}`).then((d) => (setData(d), setError(undefined)), (e) => setError(errorText(e))).finally(() => setBusy(false));
  };
  useEffect(() => load(), [table.id, version]); // eslint-disable-line react-hooks/exhaustive-deps
  const ranges = data?.columns.map((_, i) => {
    const nums = data.rows.map((r) => Number(r[i])).filter(Number.isFinite);
    return nums.length ? { min: Math.min(...nums), max: Math.max(...nums) } : undefined;
  });
  const numeric = (i: number) => data!.rows.some((r) => typeof r[i] === "number");
  return (
    <div className="flex min-h-0 flex-1 flex-col gap-2 p-5">
      <div className="flex flex-wrap items-center gap-2">
        <div className="min-w-0 flex-1">
          <div className="text-[15px] font-semibold">{table.name}</div>
          {table.description && <div className="text-[12.5px] text-muted-foreground">{table.description}</div>}
        </div>
        <span className="text-[12px] text-muted-foreground tabular-nums">{data ? `${data.rows.length.toLocaleString()} rows${data.truncated ? ` (of ${data.truncated.toLocaleString()})` : ""} · ${data.ms} ms` : ""}</span>
        <Button variant="ghost" size="sm" onClick={() => setShowQuery(!showQuery)}><CodeIcon /> Query</Button>
        <Button variant="ghost" size="sm" onClick={() => load(true)} disabled={busy}>{busy ? <Loader2Icon className="animate-spin" /> : <RefreshCwIcon />} Refresh</Button>
      </div>
      {showQuery && data && <pre className="max-h-48 overflow-auto rounded-2xl border bg-muted/30 p-3 font-mono text-[11.5px]">{data.query}</pre>}
      {error && <ErrorBox>{error}</ErrorBox>}
      {data ? (
        <div className={cn("min-h-0 self-start overflow-auto rounded-xl border bg-card", busy && "opacity-70")}>
          <table className="border-collapse text-[12.5px]">
            <thead className="sticky top-0 bg-card">
              <tr>
                {data.columns.map((c, i) => (
                  <th key={c.name} style={c.width ? { minWidth: c.width } : undefined} className={cn("border-b-2 border-foreground/70 px-3 py-1.5 text-left font-semibold whitespace-nowrap", numeric(i) && "text-right")}>{c.name}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {data.rows.map((r, n) => (
                <tr key={n} className="hover:bg-muted/40">
                  {data.columns.map((c, i) => (
                    <td key={c.name} style={cellStyle(r[i], c.name, data.formats, ranges?.[i])} className={cn("border-b border-border/60 px-3 py-1 whitespace-nowrap", typeof r[i] === "number" && "text-right tabular-nums")}>{formatValue(r[i], c.format)}</td>
                  ))}
                </tr>
              ))}
            </tbody>
            {data.total && (
              <tfoot className="sticky bottom-0 bg-card">
                <tr>
                  {data.columns.map((c, i) => (
                    <td key={c.name} className={cn("border-t-2 border-foreground/70 px-3 py-1.5 font-semibold whitespace-nowrap", typeof data.total![i] === "number" && "text-right tabular-nums")}>{formatValue(data.total![i], c.format)}</td>
                  ))}
                </tr>
              </tfoot>
            )}
          </table>
          {!data.rows.length && <div className="p-4 text-[13px] text-muted-foreground">No rows.</div>}
        </div>
      ) : (
        !error && <div className="flex flex-1 items-center justify-center gap-2 text-[13px] text-muted-foreground"><Loader2Icon className="size-4 animate-spin" /> Computing…</div>
      )}
    </div>
  );
}

