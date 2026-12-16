/**
 * A table of the database as a grid (the Library, the screens' Structure and Semantic model tabs): searched, a page at
 * a time, its cells changed by a double click (Enter keeps, Escape cancels), rows added and removed — each change made
 * as the user, checked like the assistant's (their own elements only).
 */
import { useState, type ReactNode } from "react";
import { ChevronLeftIcon, ChevronRightIcon, Loader2Icon, PlusIcon, SearchIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import { Button } from "./ui/button";
import { ErrorBox } from "./common";
import { db, useRows, type Column } from "@/lib/db";
import { errorText } from "@/lib/api";
import { cn } from "@/lib/utils";

const PAGE = 100;
const shown = (v: unknown) => (v === null || v === undefined ? "" : typeof v === "object" ? JSON.stringify(v) : String(v));
/** Columns the grid never offers to change (keys, owners, dates kept by the server). */
const FIXED = new Set(["id", "owner_id", "created_at", "updated_at", "refreshed_at", "last_refresh", "markdown", "characters"]);

export function DataGrid({ table, where, columns, editable = true, canAdd = true, canDelete = true, actions, onOpen, className, empty }: {
  table: string;
  /** Only these rows (a parent's): column = value, also given to the rows added. */
  where?: Record<string, string | number>;
  /** The columns shown (all by default). */
  columns?: string[];
  editable?: boolean;
  canAdd?: boolean;
  canDelete?: boolean;
  /** Buttons at the end of each row. */
  actions?: (row: Record<string, unknown>) => ReactNode;
  /** A click on a row's name. */
  onOpen?: (row: Record<string, unknown>) => void;
  className?: string;
  empty?: string;
}) {
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(0);
  const { data, error, loading } = useRows(table, where, { search: search || undefined, limit: PAGE, offset: page * PAGE });
  const [editing, setEditing] = useState<{ id: unknown; column: string; value: string }>();
  const [busy, setBusy] = useState(false);
  const cols: Column[] = (data?.columns ?? []).filter((c) => !columns || columns.includes(c.name));
  const writable = editable && !data?.readOnly;
  const key = data?.key ?? "id";
  const run = async (f: () => Promise<{ text?: string }>) => {
    setBusy(true);
    try {
      const r = await f();
      if (r.text && /warning/i.test(r.text)) toast.warning(r.text.slice(0, 400));
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const save = () => {
    if (!editing) return;
    const e = editing;
    setEditing(undefined);
    const col = cols.find((c) => c.name === e.column);
    const value = e.value === "" ? null : col && /INT|REAL|NUM/i.test(col.type) && !Number.isNaN(Number(e.value)) ? Number(e.value) : e.value;
    void run(() => db.update(table, String(e.id), { [e.column]: value }));
  };
  const pages = Math.max(1, Math.ceil((data?.total ?? 0) / PAGE));
  return (
    <div className={cn("flex min-h-0 flex-col gap-2", className)}>
      <div className="flex items-center gap-2">
        <div className="flex h-8 w-64 items-center gap-2 rounded-full border px-3">
          <SearchIcon className="size-3.5 text-muted-foreground" />
          <input value={search} onChange={(e) => (setSearch(e.target.value), setPage(0))} placeholder="Search" className="min-w-0 flex-1 bg-transparent text-[13px] outline-none" />
        </div>
        <span className="text-[12px] text-muted-foreground tabular-nums">{data ? `${data.total.toLocaleString()} row${data.total === 1 ? "" : "s"}` : ""}</span>
        {(busy || loading) && <Loader2Icon className="size-3.5 animate-spin text-muted-foreground" />}
        <div className="flex-1" />
        {writable && canAdd && (
          <Button variant="outline" size="sm" disabled={busy} onClick={() => void run(() => db.insert(table, { ...(where ?? {}) }))}>
            <PlusIcon /> Add a row
          </Button>
        )}
        {pages > 1 && (
          <div className="flex items-center gap-1 text-[12px] text-muted-foreground">
            <Button variant="ghost" size="icon-sm" disabled={page === 0} onClick={() => setPage(page - 1)} aria-label="Previous page"><ChevronLeftIcon /></Button>
            <span className="tabular-nums">{page + 1} / {pages}</span>
            <Button variant="ghost" size="icon-sm" disabled={page >= pages - 1} onClick={() => setPage(page + 1)} aria-label="Next page"><ChevronRightIcon /></Button>
          </div>
        )}
      </div>
      {error && <ErrorBox>{error}</ErrorBox>}
      <div className="min-h-0 flex-1 overflow-auto rounded-2xl border">
        <table className="w-full border-collapse text-[12.5px]">
          <thead className="sticky top-0 z-[1] bg-muted/80 backdrop-blur">
            <tr>
              {cols.map((c) => (
                <th key={c.name} className="border-b px-2.5 py-1.5 text-left font-medium whitespace-nowrap" title={`${c.type}${c.notnull ? ", required" : ""}${c.default !== null ? `, default ${c.default}` : ""}`}>{c.name}</th>
              ))}
              {(actions || (writable && canDelete)) && <th className="w-px border-b" />}
            </tr>
          </thead>
          <tbody>
            {data?.rows.map((r) => {
              const id = r[key];
              return (
                <tr key={String(id)} className="group hover:bg-muted/40">
                  {cols.map((c) => {
                    const on = editing && editing.id === id && editing.column === c.name;
                    const canEdit = writable && !FIXED.has(c.name) && !c.pk;
                    const text = shown(r[c.name]);
                    return (
                      <td key={c.name} onDoubleClick={() => canEdit && setEditing({ id, column: c.name, value: text })} className={cn("max-w-[360px] border-b px-2.5 py-1 align-top", canEdit && "cursor-text", /INT|REAL|NUM/i.test(c.type) && "text-right tabular-nums")}>
                        {on ? (
                          <textarea autoFocus rows={Math.min(8, Math.max(1, editing.value.split("\n").length))} value={editing.value} onChange={(e) => setEditing({ ...editing, value: e.target.value })} onBlur={save} onKeyDown={(e) => (e.key === "Enter" && !e.shiftKey ? (e.preventDefault(), save()) : e.key === "Escape" && setEditing(undefined))} className="w-full min-w-40 resize-y rounded-md border bg-background px-1.5 py-0.5 outline-none" />
                        ) : c.name === "name" && onOpen ? (
                          <button className="truncate text-left font-medium underline-offset-2 hover:underline" onClick={() => onOpen(r)}>{text}</button>
                        ) : (
                          <div className={cn("line-clamp-3 break-words", r[c.name] === null && "text-muted-foreground/50")}>{r[c.name] === null ? "null" : text}</div>
                        )}
                      </td>
                    );
                  })}
                  {(actions || (writable && canDelete)) && (
                    <td className="border-b px-1.5 py-0.5 whitespace-nowrap">
                      <div className="flex items-center gap-0.5">
                        {actions?.(r)}
                        {writable && canDelete && (
                          <Button variant="ghost" size="icon-sm" className="opacity-0 group-hover:opacity-100" aria-label="Remove the row" onClick={() => confirm("Remove this row?") && void run(() => db.remove(table, String(id)))}>
                            <Trash2Icon />
                          </Button>
                        )}
                      </div>
                    </td>
                  )}
                </tr>
              );
            })}
            {data && !data.rows.length && (
              <tr><td colSpan={cols.length + 1} className="px-3 py-6 text-center text-muted-foreground">{empty ?? "No rows."}</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}
