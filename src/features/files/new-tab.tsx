/** "Open a tab", step by step: a new document (its kind, then its name and what it needs) or a file of the folder. */
import { useEffect, useMemo, useState } from "react";
import { ArrowLeftIcon, FilePlusIcon, FolderSearchIcon, Loader2Icon, SearchIcon, UploadIcon } from "lucide-react";
import { baseName, fileName, folderOf, kindOf, NEW_KINDS, type NewKind } from "@shared/files";
import { ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { errorText, post } from "@/lib/api";
import { useRows, type DatasetRow, type ReportRow } from "@/lib/db";
import { at, projectsChanged, type Tree } from "@/lib/projects";
import { cn } from "@/lib/utils";
import { KIND_ICONS, NEW_INFO } from "./common";
import { uploadFiles } from "./tree";

type Step = "choice" | "kind" | "options" | "existing";
const selected = "border-foreground/50 bg-muted/60";

/** Rows of the library to choose one from. */
function Choose<T extends { id: number; name: string; description?: string | null }>({ rows, value, onChange, empty }: { rows?: T[]; value?: number; onChange: (r: T) => void; empty: string }) {
  const [q, setQ] = useState("");
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  const list = (rows ?? []).filter((r) => words.every((w) => `${r.name} ${r.description ?? ""}`.toLowerCase().includes(w)));
  return (
    <div className="flex flex-col gap-1.5">
      {(rows?.length ?? 0) > 6 && <input className="input" value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search" />}
      <div className="flex max-h-52 flex-col gap-1 overflow-y-auto">
        {!rows ? <Loader2Icon className="m-3 size-4 animate-spin" /> : !rows.length ? <div className="text-[13px] text-muted-foreground">{empty}</div> : list.map((r) => (
          <button type="button" key={r.id} onClick={() => onChange(r)} className={cn("rounded-xl border px-3 py-2 text-left", value === r.id && selected)}>
            <div className="truncate text-[13.5px]">{r.name}</div>
            {r.description && <div className="truncate text-[12px] text-muted-foreground">{r.description}</div>}
          </button>
        ))}
      </div>
    </div>
  );
}

export function NewTabDialog({ open, onOpenChange, folder = "", start = "choice", ensure, tree, onOpen }: { open: boolean; onOpenChange: (o: boolean) => void; /** Where a new document goes. */ folder?: string; start?: Step; /** The conversation's folder (made now when it has none). */ ensure: () => Promise<number>; tree: Tree; onOpen: (path: string) => void }) {
  const [step, setStep] = useState<Step>(start);
  const [kind, setKind] = useState<NewKind>("analysis");
  const [name, setName] = useState("");
  const [report, setReport] = useState<ReportRow>();
  const [page, setPage] = useState("");
  const [model, setModel] = useState<DatasetRow>();
  const [from, setFrom] = useState("");
  const [query, setQuery] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string>();
  useEffect(() => {
    if (open) (setStep(start), setName(""), setReport(undefined), setModel(undefined), setPage(""), setFrom(""), setQuery(""), setError(undefined));
  }, [open, start]);
  const { rows: reports } = useRows<ReportRow>(open && kind === "trainer" ? "report" : undefined, { kind: "library" }, { limit: 1000 });
  const { rows: models } = useRows<DatasetRow>(open && kind === "builder" ? "dataset" : undefined, undefined, { limit: 1000 });
  const { rows: pages } = useRows<{ id: number; name: string; display_name: string }>(report ? "page" : undefined, { report_id: report?.id }, { limit: 200 });
  const pbix = tree.entries.filter((e) => /\.pbix$/i.test(e.path)).map((e) => e.path);
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  const files = useMemo(() => tree.entries.filter((e) => kindOf(e.path, e.dir) !== "folder"), [tree.entries]);
  const found = files.filter((e) => words.every((w) => e.path.toLowerCase().includes(w)));
  const run = async (job: () => Promise<string | undefined>) => {
    setBusy(true);
    setError(undefined);
    try {
      const path = await job();
      if (path) (onOpen(path), onOpenChange(false));
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const create = () =>
    run(async () => {
      const project = await ensure();
      const { path } = await post<{ path: string }>(at(project, "new"), { type: kind, name: name.trim(), folder, report_id: report?.id, page: page || undefined, dataset_id: model?.id, from: from || undefined });
      projectsChanged();
      return path;
    });
  const ready = name.trim() && (kind !== "trainer" || report) && (kind !== "builder" || model || from);
  const title = { choice: "Open a tab", kind: "New document", options: `New ${NEW_INFO[kind].label.toLowerCase()}`, existing: "Open a file" }[step];
  const back = step === "options" ? "kind" : "choice";
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-xl rounded-3xl">
        <DialogHeader>
          <DialogTitle className="flex items-center gap-2">
            {step !== "choice" && !(step === "kind" && start === "kind") && <Button variant="ghost" size="icon-sm" aria-label="Back" onClick={() => setStep(back)}><ArrowLeftIcon /></Button>}
            {title}
          </DialogTitle>
        </DialogHeader>
        {step === "choice" && (
          <div className="grid gap-3 sm:grid-cols-2">
            {([["kind", <FilePlusIcon key="n" />, "New document", "A report view, a report, an analysis, a presentation, an Excel file…"], ["existing", <FolderSearchIcon key="e" />, "Existing document", "A file of the folder, or one of your computer"]] as const).map(([id, icon, label, about]) => (
              <button key={id} onClick={() => setStep(id)} className="flex flex-col items-start gap-2 rounded-2xl border p-5 text-left hover:bg-muted [&_svg]:size-6">
                {icon}
                <span className="text-[15px] font-semibold">{label}</span>
                <span className="text-[12.5px] text-muted-foreground">{about}</span>
              </button>
            ))}
          </div>
        )}
        {step === "kind" && (
          <div className="grid gap-2 sm:grid-cols-2">
            {NEW_KINDS.map((k) => (
              <button key={k} onClick={() => (setKind(k), setStep("options"))} className="flex items-start gap-3 rounded-2xl border p-3.5 text-left hover:bg-muted [&_svg]:mt-0.5 [&_svg]:size-5 [&_svg]:shrink-0">
                {KIND_ICONS[k]}
                <span><span className="block text-[14px] font-medium">{NEW_INFO[k].label}</span><span className="text-[12px] text-muted-foreground">{NEW_INFO[k].about}</span></span>
              </button>
            ))}
          </div>
        )}
        {step === "options" && (
          <form className="flex min-w-0 flex-col gap-4" onSubmit={(e) => (e.preventDefault(), ready && !busy && void create())}>
            {kind === "trainer" && (
              <div className="flex flex-col gap-1.5">
                <span className="label">Report of the Library</span>
                <Choose rows={reports} value={report?.id} onChange={(r) => (setReport(r), setPage(""), !name && setName(r.name))} empty="No report in the Library yet: add one there by its link." />
                {report && (pages?.length ?? 0) > 1 && <select className="input" value={page} onChange={(e) => setPage(e.target.value)}><option value="">Its first page</option>{pages!.map((p) => <option key={p.id} value={p.name}>{p.display_name}</option>)}</select>}
              </div>
            )}
            {kind === "builder" && (
              <div className="flex flex-col gap-1.5">
                <span className="label">Semantic model of the Library</span>
                {!from && <Choose rows={models} value={model?.id} onChange={setModel} empty="No semantic model in the Library yet: add one there by its link." />}
                {pbix.length > 0 && <select className="input" value={from} onChange={(e) => (setFrom(e.target.value), !name && e.target.value && setName(baseName(e.target.value)))}><option value="">…or start from a .pbix of the folder</option>{pbix.map((p) => <option key={p}>{p}</option>)}</select>}
              </div>
            )}
            <label className="flex flex-col gap-1.5"><span className="label">Name</span><input autoFocus className="input" value={name} onChange={(e) => setName(e.target.value)} placeholder="Sales review" /></label>
            {folder && <div className="text-[12.5px] text-muted-foreground">In {folder}/</div>}
            {error && <ErrorBox>{error}</ErrorBox>}
            <Button type="submit" variant="dark" disabled={!ready || busy} className="self-end">{busy && <Loader2Icon className="animate-spin" />} Create</Button>
          </form>
        )}
        {step === "existing" && (
          <div className="flex min-w-0 flex-col gap-2">
            <div className="flex items-center gap-2 rounded-xl border px-3"><SearchIcon className="size-4 text-muted-foreground" /><input autoFocus value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Find a file of the folder" className="h-10 flex-1 bg-transparent text-[14px] outline-none" /></div>
            <div className="max-h-[45vh] min-h-32 overflow-y-auto">
              {found.slice(0, 300).map((e) => (
                <button key={e.path} onClick={() => (onOpen(e.path), onOpenChange(false))} className="flex w-full items-center gap-2.5 rounded-xl px-3 py-1.5 text-left text-[13.5px] hover:bg-muted [&_svg]:size-4 [&_svg]:shrink-0">
                  {KIND_ICONS[kindOf(e.path, e.dir)]}
                  <span className="truncate">{fileName(e.path)}</span>
                  <span className="min-w-0 flex-1 truncate text-[12px] text-muted-foreground">{folderOf(e.path)}</span>
                </button>
              ))}
              {!found.length && <div className="p-3 text-[13px] text-muted-foreground">{files.length ? "Nothing matches." : "The folder is empty."}</div>}
            </div>
            {error && <ErrorBox>{error}</ErrorBox>}
            <Button variant="outline" size="sm" className="self-start" disabled={busy} asChild>
              <label className="cursor-pointer">{busy ? <Loader2Icon className="animate-spin" /> : <UploadIcon />} Add one of your computer<input type="file" hidden onChange={(e) => { const f = [...(e.target.files ?? [])]; if (f.length) void run(async () => (await uploadFiles(await ensure(), f, folder))[0]); }} /></label>
            </Button>
          </div>
        )}
      </DialogContent>
    </Dialog>
  );
}
