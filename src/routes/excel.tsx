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
import { SheetGrid, type View } from "@/features/workbook/sheet-grid";
import { Empty } from "@/components/common";
import { Button } from "@/components/ui/button";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { api, errorText, post } from "@/lib/api";
import { db, dbChanged } from "@/lib/db";

export const Route = createFileRoute("/excel")({ component: Excel, validateSearch: screenSearch });

type WorkbookRow = { id: number; name: string; description: string | null; version: number; sheets: string | null; size: number | null };
const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

/** Sends a workbook file: a new row (its id). */
async function uploadWorkbook(file: File) {
  const form = new FormData();
  form.append("file", file, file.name);
  const r = await api<{ id: number }>("/workbooks", { method: "POST", body: form });
  dbChanged();
  return r.id;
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
