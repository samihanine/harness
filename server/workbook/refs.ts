/**
 * References in Excel formulas followed through the structural changes of a workbook (rows or columns inserted or
 * removed, a sheet renamed or deleted), as Excel does: used for the cells' formulas and for what is kept from the
 * original file (charts, pivot tables, sparklines, defined names: server/workbook/keep.ts).
 */
export type Step =
  | { kind: "row" | "col"; sheet: string; at: number; /** Inserted (> 0) or removed (< 0). */ by: number }
  | { kind: "rename"; from: string; to: string }
  | { kind: "delete"; sheet: string };

export const colName = (n: number) => {
  let s = "";
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
};
export const colNumber = (s: string) => s.toUpperCase().split("").reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);

/** A sheet's name as formulas write it (quoted when needed). */
export const sheetRef = (n: string) => (/^[A-Za-z_\u00C0-\u024F][\w.\u00C0-\u024F]*$/.test(n) && !/^[A-Z]{1,3}\d+$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

/** One coordinate after the change; `end`: the last one of a range; undefined: it is gone. */
function move(n: number, s: { at: number; by: number }, end = false): number | undefined {
  if (n < s.at) return n;
  if (s.by >= 0) return n + s.by;
  const last = s.at - s.by - 1;
  if (n > last) return n + s.by;
  return end ? s.at - 1 : s.at;
}
/** A range's two ends after the change (undefined: all of it was removed). */
function span(a: number, b: number, s: { at: number; by: number }): [number, number] | undefined {
  if (s.by < 0 && a >= s.at && b <= s.at - s.by - 1) return undefined;
  return [move(a, s)!, move(b, s, true)!];
}

const SHEET = `(?:'(?:[^']|'')+'|[A-Za-z_\\u00C0-\\u024F][\\w.\\u00C0-\\u024F]*)!`;
const CELLS = new RegExp(`(?<![\\w!'.\\]$\\u00C0-\\u024F])(${SHEET})?(\\$?)([A-Za-z]{1,3})(\\$?)(\\d{1,7})(?::(\\$?)([A-Za-z]{1,3})(\\$?)(\\d{1,7}))?(?![\\w(!.])`, "g");
const COLUMNS = new RegExp(`(?<![\\w!'.\\]$:\\u00C0-\\u024F])(${SHEET})?(\\$?)([A-Za-z]{1,3}):(\\$?)([A-Za-z]{1,3})(?![\\w(!.:])`, "g");
const ROWS = new RegExp(`(?<![\\w!'.\\]$:\\u00C0-\\u024F])(${SHEET})?(\\$?)(\\d{1,7}):(\\$?)(\\d{1,7})(?![\\w(!.:])`, "g");
const nameOf = (prefix: string) => (prefix.startsWith("'") ? prefix.slice(1, -2).replace(/''/g, "'") : prefix.slice(0, -1));

/** A formula (without "=") after one change; `sheet`: the one it is on (references without a sheet name). */
export function follow(formula: string, step: Step, sheet?: string): string {
  // Texts between quotes are left alone.
  return formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => (i % 2 ? part : followPart(part, step, sheet)))
    .join("");
}

function followPart(f: string, s: Step, sheet?: string): string {
  if (s.kind === "rename") return f.replace(new RegExp(`(?<![\\w!'.\\]\\u00C0-\\u024F])${SHEET}`, "g"), (p) => (same(nameOf(p), s.from) ? `${sheetRef(s.to)}!` : p));
  if (s.kind === "delete") return f.replace(new RegExp(`(?<![\\w!'.\\]\\u00C0-\\u024F])(${SHEET})\\$?[A-Za-z]{0,3}\\$?\\d*(?::\\$?[A-Za-z]{0,3}\\$?\\d*)?`, "g"), (all, p: string) => (same(nameOf(p), s.sheet) ? "#REF!" : all));
  const mine = (prefix?: string) => (prefix ? same(nameOf(prefix), s.sheet) : sheet !== undefined && same(sheet, s.sheet));
  let out = f.replace(CELLS, (all, p: string | undefined, d1: string, c1: string, e1: string, r1: string, d2?: string, c2?: string, e2?: string, r2?: string) => {
    if (!mine(p)) return all;
    const col = s.kind === "col";
    const a = col ? colNumber(c1) : Number(r1);
    const b = c2 ? (col ? colNumber(c2) : Number(r2)) : a;
    const moved = span(a, b, s);
    if (!moved) return `${p ?? ""}#REF!`;
    const cell = (d: string, c: string, e: string, r: string, n: number) => `${d}${col ? colName(n) : c}${e}${col ? r : n}`;
    return `${p ?? ""}${cell(d1, c1, e1, r1, moved[0])}${c2 ? `:${cell(d2!, c2, e2!, r2!, moved[1])}` : ""}`;
  });
  const whole = (re: RegExp, read: (x: string) => number, write: (n: number) => string) =>
    (out = out.replace(re, (all, p: string | undefined, d1: string, a: string, d2: string, b: string) => {
      if (!mine(p)) return all;
      const moved = span(read(a), read(b), s);
      return moved ? `${p ?? ""}${d1}${write(moved[0])}:${d2}${write(moved[1])}` : `${p ?? ""}#REF!`;
    }));
  if (s.kind === "col") whole(COLUMNS, colNumber, colName);
  else whole(ROWS, Number, String);
  return out;
}

export const followAll = (formula: string, steps: Step[], sheet?: string) => {
  let on = sheet;
  return steps.reduce((f, s) => {
    const next = follow(f, s, on);
    if (s.kind === "rename" && on && same(on, s.from)) on = s.to;
    return next;
  }, formula);
};

/** What a sheet of the original is called now (undefined: deleted). */
export function sheetNow(name: string, steps: Step[]): string | undefined {
  let n: string | undefined = name;
  for (const s of steps) {
    if (n === undefined) break;
    if (s.kind === "rename" && same(s.from, n)) n = s.to;
    else if (s.kind === "delete" && same(s.sheet, n)) n = undefined;
  }
  return n;
}
/** The row and column changes of one sheet of the original, whatever its name was at each moment. */
export function movesOf(name: string, steps: Step[]) {
  let n = name;
  const out: { kind: "row" | "col"; at: number; by: number }[] = [];
  for (const s of steps) {
    if (s.kind === "rename" && same(s.from, n)) n = s.to;
    else if ((s.kind === "row" || s.kind === "col") && same(s.sheet, n)) out.push(s);
  }
  return out;
}
/** A row or column number (1-based) after a sheet's changes; an end that was removed falls back to the place it was. */
export const moveLine = (n: number, kind: "row" | "col", moves: ReturnType<typeof movesOf>, end = false) => moves.filter((m) => m.kind === kind).reduce((x, m) => Math.max(1, move(x, m, end)!), n);
