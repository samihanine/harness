/**
 * Choosing what a screen works on, from the database: the element in the screen's header (the address's `?item=`,
 * else the last one chosen here), checklists of library items (inspirations), and the dialog adding a report or a
 * model to the library — any one the user can open in Power BI, found in their workspaces and apps or by a link.
 */
import { useEffect, useState } from "react";
import { Link } from "@tanstack/react-router";
import { CheckIcon, ChevronDownIcon, ChevronLeftIcon, ChevronRightIcon, LibraryIcon, Loader2Icon, PencilIcon, PlusIcon, SearchIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import { datasetUrl, isPowerBiLink, parseLink, reportUrl } from "@shared/links";
import { Button } from "./ui/button";
import { Dialog, DialogContent, DialogHeader, DialogTitle } from "./ui/dialog";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuSeparator, DropdownMenuTrigger } from "./ui/dropdown-menu";
import { errorText, get } from "@/lib/api";
import { useRows } from "@/lib/db";
import { useItemParam } from "@/lib/params";
import { cn } from "@/lib/utils";

/** Several links in one text: separated by commas, spaces between them or new lines. */
export const linksOf = (text: string) => text.split(/[,\n]+|\s+(?=https?:\/\/)/).map((l) => l.trim()).filter(Boolean);

/** Adds links one after the other, with a progress bar (`progress`); says what was added and what failed. */
export function useAddMany(addOne: (link: string) => Promise<number | void>, nouns: [string, string]) {
  const [progress, setProgress] = useState<{ done: number; total: number; current?: string }>();
  const run = async (links: string[]) => {
    const failed: string[] = [];
    let added = 0;
    for (const [i, link] of links.entries()) {
      setProgress({ done: i, total: links.length, current: link });
      try {
        const n = await addOne(link);
        added += typeof n === "number" ? n : 1;
      } catch (e) {
        failed.push(`${links.length > 1 ? `${link.length > 70 ? `${link.slice(0, 70)}…` : link}: ` : ""}${errorText(e)}`);
      }
    }
    setProgress(undefined);
    if (added) toast.success(`${added} ${added > 1 ? nouns[1] : nouns[0]} added.`);
    for (const f of failed) toast.error(f, { duration: 12_000 });
    return { added, failed: failed.length };
  };
  return { progress, run };
}

/** The progress of several links being added. */
export function AddProgress({ progress }: { progress?: { done: number; total: number; current?: string } }) {
  if (!progress) return null;
  return (
    <div className="flex flex-col gap-1.5">
      <div className="h-2 overflow-hidden rounded-full bg-muted">
        <div className="h-full rounded-full bg-primary transition-all duration-300" style={{ width: `${Math.max(4, (progress.done / progress.total) * 100)}%` }} />
      </div>
      <div className="flex items-center gap-2 text-[12px] text-muted-foreground">
        <Loader2Icon className="size-3.5 shrink-0 animate-spin" />
        <span className="tabular-nums">{progress.done + 1} / {progress.total}</span>
        <span className="truncate">{progress.current}</span>
      </div>
    </div>
  );
}

type CatalogItem = { id: string; name: string; groupId?: string; appId?: string; workspace: string };
const PAGE = 20;
const noun = (kind: string) => (kind === "dataset" ? "semantic model" : kind);
type Named = { id: number; name?: string; title?: string; description?: string | null };
export const nameOf = (r: Named) => r.name ?? r.title ?? `#${r.id}`;

/**
 * The element of a screen: a row of `table` (`where`: which ones), chosen in the address or last chosen here, else the
 * first one (`firstByDefault`). `select("")` shows none (to create one).
 */
export function useElement<T extends Named>(screen: string, table: string, where?: Record<string, string | number>, firstByDefault = true) {
  const { rows, error, loading } = useRows<T>(table, where, { limit: 1000 });
  const [id, select] = useItemParam(`picked:${screen}:${table}`);
  const list = [...(rows ?? [])].reverse();
  const current = id === "" && !firstByDefault ? undefined : (list.find((r) => String(r.id) === id) ?? (firstByDefault && !id ? list[0] : undefined));
  return { rows: list, current, select: (x: number | string) => select(String(x)), error, loading };
}

/** The picker in a screen's header: the rows, and (for the user's own work) create, rename, remove. */
export function RowPicker<T extends Named>({ rows, current, onSelect, onCreate, createLabel, onRename, onDelete, empty, library }: { rows: T[]; current?: T; onSelect: (id: number) => void; onCreate?: () => void; createLabel?: string; onRename?: (r: T, name: string) => void; onDelete?: (r: T) => void; empty: string; /** "Manage in the library" (its tab). */ library?: string }) {
  return (
    <DropdownMenu>
      <DropdownMenuTrigger asChild>
        <button className="flex max-w-[420px] items-center gap-1 rounded-full px-2 py-1 text-[15px] text-muted-foreground hover:bg-muted hover:text-foreground">
          <span className="truncate">{current ? nameOf(current) : empty}</span>
          <ChevronDownIcon className="size-4 shrink-0" />
        </button>
      </DropdownMenuTrigger>
      <DropdownMenuContent align="start" className="max-h-[70vh] w-96 overflow-y-auto">
        {rows.map((it) => (
          <DropdownMenuItem key={it.id} onSelect={() => onSelect(it.id)} className="group items-start">
            <CheckIcon className={cn("mt-0.5 size-4", it.id === current?.id ? "opacity-100" : "opacity-0")} />
            <div className="min-w-0 flex-1">
              <div className="truncate">{nameOf(it)}</div>
              {it.description && <div className="line-clamp-2 text-[11.5px] text-muted-foreground">{it.description}</div>}
            </div>
            {onRename && (
              <button className="opacity-0 group-hover:opacity-100" aria-label="Rename" onClick={(e) => { e.stopPropagation(); const next = prompt("Name", nameOf(it)); if (next?.trim()) onRename(it, next.trim()); }}>
                <PencilIcon className="size-3.5" />
              </button>
            )}
            {onDelete && (
              <button className="opacity-0 group-hover:opacity-100" aria-label="Remove" onClick={(e) => { e.stopPropagation(); if (confirm(`Remove "${nameOf(it)}"?`)) onDelete(it); }}>
                <Trash2Icon className="size-3.5" />
              </button>
            )}
          </DropdownMenuItem>
        ))}
        {!rows.length && <div className="px-2 py-1.5 text-[13px] text-muted-foreground">Nothing yet.</div>}
        {(onCreate || library) && <DropdownMenuSeparator />}
        {onCreate && <DropdownMenuItem onSelect={onCreate}><PlusIcon /> {createLabel ?? "New"}</DropdownMenuItem>}
        {library && (
          <DropdownMenuItem asChild>
            <Link to="/library" search={{ tab: library } as never}><LibraryIcon /> Manage in the library</Link>
          </DropdownMenuItem>
        )}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/** Library rows to check (the inspirations a screen's assistant reads, a Teams assistant's reports…). */
export function RowChecklist({ table, ids, setIds, title, hint, where }: { table: string; ids: number[]; setIds: (ids: number[]) => void; title: string; hint: string; where?: Record<string, string | number> }) {
  const { rows, loading, error } = useRows<Named>(table, where, { limit: 1000 });
  return (
    <div className="mx-auto flex max-w-3xl flex-col gap-3 p-6">
      <div className="flex items-center gap-3">
        <div className="flex-1">
          <div className="text-[15px] font-semibold">{title}</div>
          <div className="text-[13px] text-muted-foreground">{hint}</div>
        </div>
        <Button variant="outline" size="sm" asChild><Link to="/library" search={{ tab: table } as never}><LibraryIcon /> Library</Link></Button>
      </div>
      {loading && <div className="flex items-center gap-2 text-[13px] text-muted-foreground"><Loader2Icon className="size-4 animate-spin" /> Reading the library…</div>}
      {error && <div className="text-[13px] text-destructive">{error}</div>}
      {(rows ?? []).map((r) => {
        const on = ids.includes(r.id);
        return (
          <button key={r.id} onClick={() => setIds(on ? ids.filter((x) => x !== r.id) : [...ids, r.id])} className={cn("flex items-start gap-3 rounded-2xl border px-4 py-3 text-left", on && "border-foreground/40 bg-muted/50")}>
            <span className={cn("mt-0.5 flex size-5 shrink-0 items-center justify-center rounded-md border", on && "border-foreground bg-foreground text-background")}>{on && <CheckIcon className="size-3.5" />}</span>
            <div className="min-w-0 flex-1">
              <div className="text-[14px]">{nameOf(r)}</div>
              {r.description && <div className="line-clamp-2 text-[12.5px] text-muted-foreground">{r.description}</div>}
            </div>
          </button>
        );
      })}
      {rows && !rows.length && <div className="text-[13px] text-muted-foreground">The library has none yet.</div>}
    </div>
  );
}

/** Adds a report or a model to the library: from the user's workspaces and apps, page by page, or a pasted link. */
export function AddDialog({ kind, open, onOpenChange, onAdd }: { kind: "report" | "dataset"; open: boolean; onOpenChange: (o: boolean) => void; onAdd: (link: string) => Promise<void> }) {
  const [catalog, setCatalog] = useState<CatalogItem[]>();
  const [error, setError] = useState<string>();
  const [query, setQuery] = useState("");
  const [page, setPage] = useState(0);
  const [busy, setBusy] = useState<string>();
  useEffect(() => {
    if (!open || catalog) return;
    get<CatalogItem[]>(kind === "report" ? "/powerbi/reports" : "/powerbi/datasets").then(setCatalog, (e) => setError(errorText(e)));
  }, [open, kind, catalog]);
  useEffect(() => setPage(0), [query]);
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  const matching = (catalog ?? []).filter((c) => words.every((w) => `${c.name} ${c.workspace}`.toLowerCase().includes(w)));
  const shown = matching.slice(page * PAGE, page * PAGE + PAGE);
  const pages = Math.max(1, Math.ceil(matching.length / PAGE));
  const links = linksOf(query).filter(isPowerBiLink);
  const link = links.length === 1 ? parseLink(links[0]) : undefined;
  const many = useAddMany(onAdd, [noun(kind), `${noun(kind)}s`]);
  const addAll = async () => {
    const r = await many.run(links);
    if (!r.failed) (onOpenChange(false), setQuery(""));
  };
  const add = async (key: string, url: string) => {
    setBusy(key);
    try {
      await onAdd(url);
      toast.success(`${noun(kind)[0].toUpperCase()}${noun(kind).slice(1)} added.`);
      onOpenChange(false);
      setQuery("");
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(undefined);
    }
  };
  const urlOf = (c: CatalogItem) => (kind === "report" ? reportUrl(c) : datasetUrl(c));
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-xl rounded-3xl">
        <DialogHeader>
          <DialogTitle>Add a {noun(kind)} to the library</DialogTitle>
        </DialogHeader>
        <div className="flex items-center gap-2 rounded-xl border px-3">
          <SearchIcon className="size-4 text-muted-foreground" />
          <input autoFocus value={query} onChange={(e) => setQuery(e.target.value)} onKeyDown={(e) => e.key === "Enter" && links.length && !busy && !many.progress && void (links.length > 1 ? addAll() : add("link", links[0]))} placeholder={kind === "report" ? "Search, or paste report addresses (several: separated by commas)" : "Search, or paste links of models or of their reports (several: commas)"} className="h-10 flex-1 bg-transparent text-[14px] outline-none" />
        </div>
        {links.length > 1 && (
          <Button variant="dark" onClick={() => void addAll()} disabled={!!many.progress}>
            {many.progress ? <Loader2Icon className="animate-spin" /> : <PlusIcon />} Add the {links.length} links
          </Button>
        )}
        <AddProgress progress={many.progress} />
        {link && (
          <Button variant="dark" onClick={() => void add("link", links[0])} disabled={!!busy}>
            {busy === "link" ? <Loader2Icon className="animate-spin" /> : <PlusIcon />} {kind === "dataset" && link.report && !link.dataset ? "Add this report's semantic model" : "Add from the link"}
          </Button>
        )}
        <div className="max-h-[50vh] min-h-40 overflow-y-auto">
          {error && <div className="p-3 text-[13px] text-destructive">{error}</div>}
          {!catalog && !error && (
            <div className="flex items-center gap-2 p-3 text-[13px] text-muted-foreground">
              <Loader2Icon className="size-4 animate-spin" /> Loading your {kind === "report" ? "reports" : "models"} (workspaces and apps)…
            </div>
          )}
          {shown.map((c) => (
            <button key={c.id} onClick={() => void add(c.id, urlOf(c))} disabled={!!busy} className="flex w-full items-center gap-3 rounded-xl px-3 py-2 text-left hover:bg-muted disabled:opacity-60">
              <div className="min-w-0 flex-1">
                <div className="truncate text-[14px] font-medium">{c.name}</div>
                <div className="truncate text-[12px] text-muted-foreground">{c.workspace}</div>
              </div>
              {busy === c.id && <Loader2Icon className="size-4 animate-spin" />}
            </button>
          ))}
          {catalog && !shown.length && <div className="p-3 text-[13px] text-muted-foreground">Nothing matches.</div>}
        </div>
        <div className="flex items-center justify-end gap-2 text-[12.5px] text-muted-foreground">
          <Button variant="ghost" size="icon-sm" disabled={page === 0} onClick={() => setPage(page - 1)} aria-label="Previous page"><ChevronLeftIcon /></Button>
          <span className="tabular-nums">{page + 1} / {pages}</span>
          <Button variant="ghost" size="icon-sm" disabled={page >= pages - 1} onClick={() => setPage(page + 1)} aria-label="Next page"><ChevronRightIcon /></Button>
        </div>
      </DialogContent>
    </Dialog>
  );
}

