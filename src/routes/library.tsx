/**
 * Library: the database's tables as the user may see them, each in a grid to read and change (as the assistant does:
 * their own rows only, checked). Semantic models, reports and documents (SharePoint, Confluence) are added by their links (several at once) and read
 * again in one click; everything the user may see is downloaded as JSON.
 */
import { useEffect, useState } from "react";
import { createFileRoute, useNavigate } from "@tanstack/react-router";
import { BarChart3Icon, BotIcon, DatabaseIcon, DownloadIcon, FileTextIcon, FlaskConicalIcon, LayoutTemplateIcon, Loader2Icon, MessagesSquareIcon, PlusIcon, PresentationIcon, RefreshCwIcon, SheetIcon, TableIcon } from "lucide-react";
import { toast } from "sonner";
import { Workspace } from "@/components/workspace";
import { DataGrid } from "@/components/data-grid";
import { AddDialog, AddProgress, linksOf, useAddMany } from "@/components/pickers";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { errorText, get, post } from "@/lib/api";
import { dbChanged } from "@/lib/db";
import { useLocal } from "@/lib/store";

export const Route = createFileRoute("/library")({ component: Library, validateSearch: (q: Record<string, unknown>) => ({ tab: typeof q.tab === "string" ? q.tab : undefined }) });

type TabId = "dataset" | "report" | "resource" | "presentation" | "analysis" | "workbook" | "layout" | "messenger" | "conversation" | "tables";
const TABS: { id: TabId; label: string; icon: React.ReactNode; hint: string }[] = [
  { id: "dataset", label: "Semantic models", icon: <DatabaseIcon />, hint: "Power BI models added by their link: their tables, columns, measures and relationships are read when added (Refresh reads them again). Public ones are everyone's." },
  { id: "report", label: "Reports", icon: <BarChart3Icon />, hint: "Power BI reports: added by link (read only: shown and taken as inspiration) or Builder reports — folders of PBIR files changed by the assistant. Its definition is read when the access allows it, else it is embed only." },
  { id: "resource", label: "Documents", icon: <FileTextIcon />, hint: "SharePoint / OneDrive documents by their link (a folder's link adds its files) and Confluence pages, read as markdown. The assistant finds them by their name and description: write a good description." },
  { id: "presentation", label: "Presentations", icon: <PresentationIcon />, hint: "Your presentations (Presenter): slides, their Power BI views and filters." },
  { id: "analysis", label: "Analyses", icon: <FlaskConicalIcon />, hint: "Your analyses (Data Scientist): sources, tables, columns, filters, formats." },
  { id: "workbook", label: "Workbooks", icon: <SheetIcon />, hint: "Your Excel workbooks (Excel screen): their files are changed by the assistant; here only their name and description." },
  { id: "layout", label: "Layouts", icon: <LayoutTemplateIcon />, hint: "Slide layouts: the company's (built in) and everyone's public ones, reusable in every presentation." },
  { id: "messenger", label: "Teams assistants", icon: <BotIcon />, hint: "Your Teams assistants and their settings." },
  { id: "conversation", label: "Conversations", icon: <MessagesSquareIcon />, hint: "Your conversations with the assistants." },
  { id: "tables", label: "All tables", icon: <TableIcon />, hint: "Every table the assistant reads and writes." },
];
const COLUMNS: Partial<Record<TabId, string[]>> = {
  dataset: ["id", "name", "description", "public", "workspace_id", "pbi_id", "warnings", "refreshed_at"],
  report: ["id", "name", "description", "kind", "detail", "dataset_id", "public", "format", "refreshed_at"],
  resource: ["id", "name", "description", "type", "characters", "public", "error", "modified_at", "last_refresh"],
  presentation: ["id", "title", "description", "updated_at"],
  analysis: ["id", "title", "description", "updated_at"],
  workbook: ["id", "name", "description", "sheets", "size", "version", "updated_at"],
  layout: ["id", "key", "name", "description", "look", "favorite", "builtin", "public"],
  messenger: ["id", "name", "description", "enabled", "mode", "audience", "max_per_hour", "can_dax", "can_gif", "can_excel", "can_powerpoint", "can_powerbi"],
  conversation: ["id", "screen", "title", "item_kind", "item_id", "rating", "comment", "updated_at"],
};

function AddResource({ open, onOpenChange }: { open: boolean; onOpenChange: (o: boolean) => void }) {
  const [url, setUrl] = useState("");
  const [description, setDescription] = useState("");
  const links = linksOf(url);
  const many = useAddMany(async (link) => {
    const r = await post<{ ids: number[] }>("/library/resources", { url: link, description: description.trim() || undefined });
    dbChanged();
    return r.ids.length;
  }, ["document", "documents"]);
  const add = async () => {
    const r = await many.run(links);
    if (!r.failed) (onOpenChange(false), setUrl(""), setDescription(""));
  };
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-xl rounded-3xl">
        <DialogHeader>
          <DialogTitle>Add documents</DialogTitle>
        </DialogHeader>
        <div className="text-[13px] text-muted-foreground">Links of SharePoint or OneDrive documents (pdf, Word, Excel, PowerPoint, csv, text…) or folders (their files are added, not their sub-folders), or of Confluence pages (…/pages/&lt;id&gt;/…, …/wiki/x/&lt;code&gt;; Settings › Confluence). Several: separated by commas. Each is read as markdown, whole; a Confluence page is named by its title.</div>
        <textarea autoFocus value={url} onChange={(e) => setUrl(e.target.value)} rows={3} placeholder="https://….sharepoint.com/…, https://<site>.atlassian.net/wiki/x/…" className="input h-auto py-2 font-mono text-[12.5px]" />
        <textarea value={description} onChange={(e) => setDescription(e.target.value)} rows={3} placeholder="What it is (the assistant chooses documents by their description)" className="input h-auto py-2" />
        <AddProgress progress={many.progress} />
        <Button variant="dark" disabled={!!many.progress || !links.length || !links.every((l) => /^https:\/\//.test(l))} onClick={() => void add()}>{many.progress ? <Loader2Icon className="animate-spin" /> : <PlusIcon />} Add{links.length > 1 ? ` the ${links.length} links` : ""}</Button>
      </DialogContent>
    </Dialog>
  );
}

/** Reads a library item again from Power BI or SharePoint. */
function RefreshButton({ kind, id }: { kind: "dataset" | "report" | "resource"; id: number }) {
  const [busy, setBusy] = useState(false);
  return (
    <Button variant="ghost" size="icon-sm" title="Read it again" disabled={busy} onClick={() => {
      setBusy(true);
      post(`/library/${kind}s/${id}/refresh`, {}).then(() => (toast.success("Read again."), dbChanged()), (e) => toast.error(errorText(e))).finally(() => setBusy(false));
    }}>
      {busy ? <Loader2Icon className="animate-spin" /> : <RefreshCwIcon />}
    </Button>
  );
}

function AllTables() {
  const [tables, setTables] = useState<string[]>();
  const [table, setTable] = useLocal("library:table", "dataset");
  useEffect(() => void get<string[]>("/db").then(setTables, (e) => toast.error(errorText(e))), []);
  return (
    <div className="flex min-h-0 flex-1 gap-3">
      <div className="w-52 shrink-0 overflow-auto rounded-2xl border p-1.5">
        {(tables ?? []).map((t) => (
          <button key={t} onClick={() => setTable(t)} className={`block w-full truncate rounded-lg px-2.5 py-1 text-left font-mono text-[12.5px] ${t === table ? "bg-muted font-medium" : "text-muted-foreground hover:bg-muted/60 hover:text-foreground"}`}>{t}</button>
        ))}
      </div>
      <div className="flex min-w-0 flex-1 flex-col gap-2">
        <div className="flex items-center gap-2">
          <span className="font-mono text-[13px] font-medium">{table}</span>
          <div className="flex-1" />
          {/* This table alone, every row you may see (a document's markdown whole). */}
          <Button variant="outline" size="sm" asChild><a href={`/api/db/${table}/export.json`} download><DownloadIcon /> JSON</a></Button>
          <Button variant="outline" size="sm" asChild><a href={`/api/db/${table}/export.csv`} download><DownloadIcon /> CSV</a></Button>
        </div>
        <DataGrid key={table} table={table} className="min-h-0 flex-1" />
      </div>
    </div>
  );
}

function Library() {
  const search = Route.useSearch();
  const navigate = useNavigate({ from: "/library" });
  const tab = (TABS.some((t) => t.id === search.tab) ? search.tab : "dataset") as TabId;
  const setTab = (t: TabId) => void navigate({ search: { tab: t }, replace: true });
  const [adding, setAdding] = useState<"dataset" | "report" | "resource">();
  const info = TABS.find((t) => t.id === tab)!;
  const addable = tab === "dataset" || tab === "report" || tab === "resource";
  return (
    <Workspace
      screen="library"
      title="Library"
      tabs={TABS.map(({ id, label, icon }) => ({ id, label, icon }))}
      tab={tab}
      onTab={setTab}
      scroll={false}
      actions={
        <>
          {addable && <Button variant="dark" size="sm" onClick={() => setAdding(tab)}><PlusIcon /> Add by link</Button>}
          <Button variant="outline" size="sm" asChild><a href="/api/library/export" download><DownloadIcon /> Export (JSON)</a></Button>
        </>
      }
    >
      <div className="flex min-h-0 flex-1 flex-col gap-3 p-5">
        <div className="text-[13px] text-muted-foreground">{info.hint} Double-click a cell to change it.</div>
        {tab === "tables" ? (
          <AllTables />
        ) : (
          <DataGrid
            key={tab}
            table={tab}
            columns={COLUMNS[tab]}
            className="flex-1"
            canAdd={!addable && tab !== "conversation" && tab !== "workbook"}
            actions={addable ? (r) => (
              <>
                {tab === "resource" && <Button variant="ghost" size="icon-sm" title="Download its markdown (.md)" asChild><a href={`/api/library/resources/${r.id}/markdown`} download><DownloadIcon /></a></Button>}
                <RefreshButton kind={tab as "dataset" | "report" | "resource"} id={Number(r.id)} />
              </>
            ) : undefined}
          />
        )}
      </div>
      {(adding === "dataset" || adding === "report") && (
        <AddDialog kind={adding} open onOpenChange={(o) => !o && setAdding(undefined)} onAdd={async (link) => {
          await post(`/library/${adding}s`, { link });
          dbChanged();
        }} />
      )}
      <AddResource open={adding === "resource"} onOpenChange={(o) => !o && setAdding(undefined)} />
    </Workspace>
  );
}
