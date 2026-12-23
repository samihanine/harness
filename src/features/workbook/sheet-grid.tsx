/** A workbook's sheet as the server reads it from the file (an .xlsx of the project). */
import { useEffect, useRef, useState } from "react";
import { Loader2Icon } from "lucide-react";
import { ErrorBox } from "@/components/common";
import { Pager } from "@/components/pager";
import { errorText, get } from "@/lib/api";
import { at } from "@/lib/projects";
import { cn } from "@/lib/utils";

type Cell = { v: string; s?: Record<string, string | number>; span?: [number, number] } | null;
export type View = { name: string; sheets: { name: string; hidden: boolean; color?: string }[]; rows: { n: number; height?: number; cells: Cell[] }[]; columns: { name: string; width: number }[]; frozen?: { rows: number; columns: number }; at: { row: number; column: number }; total: { rows: number; columns: number } };
/** Rows and columns the server gives at once (SHEET_PAGE). */
const PAGE = { rows: 300, columns: 40 };
const letters = (n: number): string => (n > 26 ? letters(Math.floor((n - 1) / 26)) : "") + String.fromCharCode(65 + ((n - 1) % 26));

/** A sheet page by page, as the server reads them from the file (values as formatted). */
export function SheetGrid({ project, path, sheet, version, onView }: { project: number; path: string; sheet?: string; version?: string; onView: (v: View) => void }) {
  const [view, setView] = useState<View>();
  const [error, setError] = useState<string>();
  const [loading, setLoading] = useState(false);
  // The page asked for, of this sheet (another one starts at its first).
  const [asked, setAsked] = useState<{ sheet?: string; row?: number; column?: number }>({});
  const page = asked.sheet === sheet ? asked : {};
  const scroller = useRef<HTMLDivElement>(null);
  const turn = (to: { row?: number; column?: number }) => (setAsked({ sheet, row: page.row, column: page.column, ...to }), scroller.current?.scrollTo("row" in to ? { top: 0 } : { left: 0 }));
  useEffect(() => {
    let gone = false;
    setLoading(true);
    get<View>(at(project, "sheet", path, { sheet, row: page.row, column: page.column }))
      // A sheet that is gone (renamed, removed): the first one.
      .catch((e) => (sheet ? get<View>(at(project, "sheet", path)) : Promise.reject(e)))
      .then((v) => !gone && (setView(v), setError(undefined), onView(v)), (e) => !gone && setError(errorText(e)))
      .finally(() => !gone && setLoading(false));
    return () => void (gone = true);
  }, [project, path, sheet, version, page.row, page.column]); // eslint-disable-line react-hooks/exhaustive-deps
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (!view) return <div className="flex flex-1 items-center justify-center text-muted-foreground"><Loader2Icon className="size-5 animate-spin" /></div>;
  const frozenRows = view.frozen?.rows ?? 0;
  return (
    <>
    <div ref={scroller} className={cn("relative min-h-0 flex-1 overflow-auto bg-white text-[12.5px] text-black dark:bg-neutral-50", loading && "opacity-70")}>
      <table className="border-separate border-spacing-0" style={{ tableLayout: "fixed" }}>
        <colgroup>
          <col style={{ width: 44 }} />
          {view.columns.map((c) => <col key={c.name} style={{ width: c.width }} />)}
        </colgroup>
        <thead className="sticky top-0 z-20">
          <tr>
            <th className="sticky left-0 z-30 border-r border-b border-neutral-300 bg-neutral-100" />
            {view.columns.map((c) => <th key={c.name} className="border-r border-b border-neutral-300 bg-neutral-100 px-1 py-0.5 text-center text-[11px] font-normal text-neutral-500">{c.name}</th>)}
          </tr>
        </thead>
        <tbody>
          {view.rows.map((r) => (
            <tr key={r.n} style={{ height: r.height ?? 21 }} className={cn(r.n <= frozenRows && "sticky z-10")}>
              <td className="sticky left-0 z-10 border-r border-b border-neutral-300 bg-neutral-100 px-1 text-center text-[11px] text-neutral-500">{r.n}</td>
              {r.cells.map((c, i) =>
                c === null ? null : (
                  <td key={i} rowSpan={c.span?.[0]} colSpan={c.span?.[1]} title={c.v.length > 30 ? c.v : undefined} className="overflow-hidden border-r border-b border-neutral-200 px-1 whitespace-nowrap" style={{ ...(c.s as React.CSSProperties), ...(r.n <= frozenRows && !c.s?.background ? { background: "white" } : {}) }}>
                    {c.v}
                  </td>
                ),
              )}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
    {(view.total.rows > PAGE.rows || view.total.columns > PAGE.columns) && (
      <div className="flex shrink-0 flex-wrap items-center gap-x-4 border-t px-2 py-0.5">
        <Pager what="rows" at={view.at.row} size={PAGE.rows} total={view.total.rows} onChange={(row) => turn({ row })} />
        <Pager what="columns" at={view.at.column} size={PAGE.columns} total={view.total.columns} onChange={(column) => turn({ column })} label={letters} />
      </div>
    )}
    </>
  );
}
