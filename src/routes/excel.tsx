/**
 * Excel: a workbook the user uploads (or the assistant makes), changed freely by the assistant — data, formulas,
 * sheets, formats — and downloaded. The screen only shows each sheet's first rows and columns as Excel would (values
 * as formatted, fills, fonts, merges, frozen panes), drawn again after each change; the file is the real thing.
 */
import { useEffect, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { DownloadIcon, FilePlusIcon, Loader2Icon, SheetIcon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker, useElement } from "@/components/pickers";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { api, errorText, get, post } from "@/lib/api";
import { db, dbChanged } from "@/lib/db";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/excel")({ component: Excel, validateSearch: screenSearch });

type WorkbookRow = { id: number; name: string; description: string | null; version: number; sheets: string | null; size: number | null };
type Cell = { v: string; s?: Record<string, string | number>; span?: [number, number] } | null;
type View = { name: string; sheets: { name: string; hidden: boolean; color?: string }[]; rows: { n: number; height?: number; cells: Cell[] }[]; columns: { name: string; width: number }[]; frozen?: { rows: number; columns: number }; more: { rows: number; columns: number } };

const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

/** Sends a workbook file: a new row (its id). */
async function uploadWorkbook(file: File) {
  const form = new FormData();
  form.append("file", file, file.name);
  const r = await api<{ id: number }>("/workbooks", { method: "POST", body: form });
  dbChanged();
  return r.id;
}

/** A sheet's first rows and columns, as the server reads them from the file (values as formatted). */
function SheetGrid({ workbook, sheet, version, onSheets }: { workbook: number; sheet?: string; version: number; onSheets: (v: View) => void }) {
  const [view, setView] = useState<View>();
  const [error, setError] = useState<string>();
  const [loading, setLoading] = useState(false);
  useEffect(() => {
    setLoading(true);
    get<View>(`/workbooks/${workbook}/view${sheet ? `?sheet=${encodeURIComponent(sheet)}` : ""}`)
      .then((v) => (setView(v), setError(undefined), onSheets(v)), (e) => setError(errorText(e)))
      .finally(() => setLoading(false));
  }, [workbook, sheet, version]); // eslint-disable-line react-hooks/exhaustive-deps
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

function Excel() {
  const { rows: workbooks, current, select } = useElement<WorkbookRow>("excel", "workbook");
  const [sheet, setSheet] = useState<string>();
  const [sheets, setSheets] = useState<View["sheets"]>([]);
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  useEffect(() => (setSheet(undefined), setSheets([])), [current?.id]);

  const upload = async (file?: File) => {
    if (!file) return;
    if (!/\.(xlsx|xlsm)$/i.test(file.name)) return void toast.error("An Excel workbook (.xlsx, .xlsm) is expected.");
    setBusy(true);
    try {
      select(await uploadWorkbook(file));
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const createEmpty = () => tell(post<{ id: number }>("/workbooks", { name: "New workbook" }).then((r) => (dbChanged(), select(r.id))));
  const chat = useChat({
    screen: "excel",
    item: current ? { kind: "workbook", id: current.id } : undefined,
    onEffect: (name, data) => {
      const it = data as { kind?: string; id?: number };
      if (name === "item" && it?.kind === "workbook" && it.id) select(it.id);
    },
  });
  const shown = sheet && sheets.some((s) => s.name === sheet) ? sheet : undefined;
  return (
    <Workspace
      screen="excel"
      title="Excel"
      item={<RowPicker rows={workbooks} current={current} onSelect={select} onCreate={() => input.current?.click()} createLabel="Upload a workbook" onRename={(w, name) => tell(db.update("workbook", w.id, { name }))} onDelete={(w) => tell(db.remove("workbook", w.id))} empty="No workbook" library="workbook" />}
      actions={
        <>
          <input ref={input} type="file" accept=".xlsx,.xlsm" className="hidden" onChange={(e) => (void upload(e.target.files?.[0]), (e.target.value = ""))} />
          <Button variant="outline" size="sm" disabled={busy} onClick={() => input.current?.click()}>{busy ? <Loader2Icon className="animate-spin" /> : <UploadIcon />} Upload</Button>
          {current && <Button variant="dark" size="sm" asChild><a href={`/api/workbooks/${current.id}/file?v=${current.version}`} download><DownloadIcon /> Download</a></Button>}
        </>
      }
      tabs={current && sheets.length ? sheets.map((s) => ({ id: s.name, label: s.hidden ? `${s.name} (hidden)` : s.name, icon: <SheetIcon style={s.color ? { color: s.color } : undefined} /> })) : undefined}
      tab={shown ?? sheets.find((s) => !s.hidden)?.name ?? sheets[0]?.name}
      onTab={setSheet}
      scroll={false}
      chat={<ChatPanel chat={chat} screen="excel" itemLabel={(x) => workbooks.find((w) => String(w.id) === x)?.name} accept=".xlsx,.xlsm,image/*" placeholder={current ? "Change the data, add formulas, a sheet, a format…" : "Upload a workbook, or attach one here…"} suggestions={["Add a total row and a growth column with formulas", "Format it as a clean financial table: headers, number formats, frozen header, filters", "Add a summary sheet by region with SUMIFS"]} />}
    >
      {!current ? (
        <div
          className="flex flex-1 flex-col"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => (e.preventDefault(), void upload(e.dataTransfer.files[0]))}
        >
          <Empty icon={<SheetIcon />} title="No workbook yet">
            Upload an Excel workbook (or drop it here): the assistant changes its data, formulas, sheets and formats as you ask, and you download it.
            <div className="mt-3 flex justify-center gap-2">
              <Button variant="dark" size="sm" disabled={busy} onClick={() => input.current?.click()}>{busy ? <Loader2Icon className="animate-spin" /> : <UploadIcon />} Upload a workbook</Button>
              <Button variant="outline" size="sm" onClick={createEmpty}><FilePlusIcon /> Empty workbook</Button>
            </div>
          </Empty>
        </div>
      ) : (
        <SheetGrid key={current.id} workbook={current.id} sheet={shown} version={current.version} onSheets={(v) => (setSheets(v.sheets), !shown && v.name && setSheet(v.name))} />
      )}
    </Workspace>
  );
}
