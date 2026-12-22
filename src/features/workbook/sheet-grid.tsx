/** A workbook's sheet as the server reads it from the file (an .xlsx of the project). */
import { useEffect, useState } from "react";
import { Loader2Icon } from "lucide-react";
import { ErrorBox } from "@/components/common";
import { errorText, get } from "@/lib/api";
import { at } from "@/lib/projects";
import { cn } from "@/lib/utils";

type Cell = { v: string; s?: Record<string, string | number>; span?: [number, number] } | null;
export type View = { name: string; sheets: { name: string; hidden: boolean; color?: string }[]; rows: { n: number; height?: number; cells: Cell[] }[]; columns: { name: string; width: number }[]; frozen?: { rows: number; columns: number }; more: { rows: number; columns: number } };

/** A sheet's first rows and columns, as the server reads them from the file (values as formatted). */
export function SheetGrid({ project, path, sheet, version, onView }: { project: number; path: string; sheet?: string; version?: string; onView: (v: View) => void }) {
  const [view, setView] = useState<View>();
  const [error, setError] = useState<string>();
  const [loading, setLoading] = useState(false);
  useEffect(() => {
    setLoading(true);
    get<View>(at(project, "sheet", path, { sheet }))
      // A sheet that is gone (renamed, removed): the first one.
      .catch((e) => (sheet ? get<View>(at(project, "sheet", path)) : Promise.reject(e)))
      .then((v) => (setView(v), setError(undefined), onView(v)), (e) => setError(errorText(e)))
      .finally(() => setLoading(false));
  }, [project, path, sheet, version]); // eslint-disable-line react-hooks/exhaustive-deps
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (!view) return <div className="flex flex-1 items-center justify-center text-muted-foreground"><Loader2Icon className="size-5 animate-spin" /></div>;
  const frozenRows = view.frozen?.rows ?? 0;
  return (
    <div className={cn("relative min-h-0 flex-1 overflow-auto bg-white text-[12.5px] text-black dark:bg-neutral-50", loading && "opacity-70")}>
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
      {(view.more.rows > 0 || view.more.columns > 0) && (
        <div className="sticky left-0 px-3 py-2 text-[12px] text-neutral-500">
          The first rows and columns only: {view.more.rows ? `${view.more.rows.toLocaleString()} more rows` : ""}{view.more.rows && view.more.columns ? ", " : ""}{view.more.columns ? `${view.more.columns} more columns` : ""} in the file.
        </div>
      )}
    </div>
  );
}

