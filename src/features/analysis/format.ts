/** Values as shown in tables, key figures and charts. */
import type { Conditional } from "@shared/mdx";
import { sameColumn } from "@shared/mdx";

/** A value as its Excel-style format shows it (#,##0 / 0.0% / 0.00 € / #,##0,,"M" …). */
export function formatValue(v: unknown, format?: string | null): string {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}(T|$)/.test(v)) {
    const d = new Date(v.length === 10 ? `${v}T00:00:00` : v.replace(/Z$/, ""));
    return Number.isNaN(d.getTime()) ? v : /h|m:s/i.test(format ?? "") ? d.toLocaleString() : d.toLocaleDateString();
  }
  // A text stays as it is, unless a number format is asked ("2025" is a year, "007" a code).
  const n = typeof v === "number" ? v : format && typeof v === "string" && v.trim() !== "" && !Number.isNaN(Number(v)) ? Number(v) : undefined;
  if (n === undefined) return typeof v === "boolean" ? (v ? "Yes" : "No") : String(v);
  const code = (format ?? "").split(";")[0];
  const number = code.match(/[#0][#0,.]*/)?.[0];
  if (!number) return Number.isInteger(n) ? n.toLocaleString() : n.toLocaleString(undefined, { maximumFractionDigits: 2 });
  // Commas after the last digit: thousands left out (#,##0,, is in millions).
  const scale = number.match(/,+$/)?.[0].length ?? 0;
  const decimals = number.replace(/,+$/, "").split(".")[1]?.length ?? 0;
  const least = number.replace(/,+$/, "").split(".")[1]?.replace(/[^0]/g, "").length ?? 0;
  const text = ((code.includes("%") ? n * 100 : n) / 1000 ** scale).toLocaleString(undefined, { minimumFractionDigits: least, maximumFractionDigits: decimals, useGrouping: number.replace(/,+$/, "").includes(",") });
  const i = code.indexOf(number);
  const clean = (s: string) => s.replace(/["\\]/g, "").replace(/\[\$([^\]-]*)[^\]]*\]/g, "$1");
  return `${clean(code.slice(0, i))}${text}${clean(code.slice(i + number.length))}`;
}

/** A figure in short, for the axes (12.5K, 3.1M). */
export const shortNumber = (n: number, format?: string) => (format?.includes("%") ? `${(n * 100).toLocaleString(undefined, { maximumFractionDigits: 1 })}%` : Intl.NumberFormat(undefined, { notation: Math.abs(n) >= 10_000 ? "compact" : "standard", maximumFractionDigits: Math.abs(n) >= 10_000 ? 1 : 2 }).format(n));

/** The style of a cell from the table's conditional formats (scales and bars against the column's values). */
export function cellStyle(v: unknown, column: string, formats: Conditional[], range: { min: number; max: number } | undefined): React.CSSProperties {
  const n = typeof v === "number" ? v : Number.NaN;
  const style: React.CSSProperties = {};
  for (const f of formats) {
    if (!sameColumn(f.column, column)) continue;
    const a = Number(f.value), b = Number(f.value2);
    const hit =
      f.rule === "greater" ? n > a :
      f.rule === "less" ? n < a :
      f.rule === "between" ? n >= a && n <= b :
      f.rule === "equal" ? String(v) === String(f.value) || n === a :
      f.rule === "text" ? String(v ?? "").toLowerCase().includes(String(f.value ?? "").toLowerCase()) : false;
    // A light fill keeps dark ink on it, in dark mode too.
    if (hit) Object.assign(style, f.fill && { background: f.fill, color: f.color ?? "#111111" }, f.color && { color: f.color }, f.bold && { fontWeight: 600 });
    if ((f.rule === "color_scale" || f.rule === "data_bar") && range && Number.isFinite(n)) {
      const t = range.max === range.min ? 1 : (n - range.min) / (range.max - range.min);
      if (f.rule === "color_scale") style.background = `color-mix(in srgb, ${f.fill ?? "var(--series-1)"} ${Math.round(8 + t * 47)}%, transparent)`;
      else style.backgroundImage = `linear-gradient(90deg, color-mix(in srgb, ${f.fill ?? "var(--series-1)"} 35%, transparent) ${Math.round(t * 100)}%, transparent ${Math.round(t * 100)}%)`;
    }
  }
  return style;
}
