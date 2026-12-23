/** A project made (a folder of the computer, or an empty one of the app) and its settings. */
import { useCallback, useEffect, useRef, useState } from "react";
import { ArrowUpIcon, FolderIcon, FolderOpenIcon, FolderPlusIcon, Loader2Icon, StarIcon } from "lucide-react";
import { toast } from "sonner";
import { ErrorBox, Pills } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Switch } from "@/components/ui/switch";
import { ProjectTeams } from "@/features/teams/settings";
import { del, errorText, get, patch, post } from "@/lib/api";
import { useRows } from "@/lib/db";
import { projectsChanged, type Project } from "@/lib/projects";
import { cn } from "@/lib/utils";

type Folder = { path: string; parent: string | null; folders: { name: string; path: string }[] };

/** The computer's folders, one level at a time (when the system's own dialog cannot be shown). */
function Browse({ onChoose }: { onChoose: (path: string) => void }) {
  const [at, setAt] = useState<Folder>();
  const [error, setError] = useState<string>();
  const go = (path?: string) => get<Folder>(`/projects/browse${path ? `?path=${encodeURIComponent(path)}` : ""}`).then((f) => (setAt(f), setError(undefined)), (e) => setError(errorText(e)));
  useEffect(() => void go(), []);
  return (
    <div className="flex min-w-0 flex-col gap-2 rounded-2xl border p-3">
      <div className="flex items-center gap-1.5">
        <Button type="button" variant="ghost" size="icon-sm" disabled={!at?.parent} onClick={() => void go(at!.parent!)} aria-label="Parent folder"><ArrowUpIcon /></Button>
        <span className="min-w-0 flex-1 truncate font-mono text-[12px]" title={at?.path}>{at?.path}</span>
        <Button type="button" size="sm" variant="outline" disabled={!at} onClick={() => onChoose(at!.path)}>Choose this folder</Button>
      </div>
      {error && <ErrorBox>{error}</ErrorBox>}
      <div className="max-h-52 overflow-y-auto">
        {at?.folders.map((f) => <button type="button" key={f.path} onClick={() => void go(f.path)} className="flex w-full items-center gap-2 rounded-lg px-2 py-1 text-left text-[13px] hover:bg-muted"><FolderIcon className="size-4 text-muted-foreground" /> <span className="truncate">{f.name}</span></button>)}
        {at && !at.folders.length && <div className="px-2 py-1 text-[12.5px] text-muted-foreground">No folder inside.</div>}
      </div>
    </div>
  );
}

export function NewProjectDialog({ open, onOpenChange, onMade }: { open: boolean; onOpenChange: (o: boolean) => void; onMade: (p: Project) => void }) {
  const [place, setPlace] = useState<"folder" | "empty">("folder");
  const [name, setName] = useState("");
  const [path, setPath] = useState("");
  const [browse, setBrowse] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string>();
  useEffect(() => void (open && (setPlace("folder"), setName(""), setPath(""), setBrowse(false), setError(undefined))), [open]);
  const chosen = (p: string) => (setPath(p), setBrowse(false), !name && setName(p.split(/[\\/]/).filter(Boolean).pop() ?? ""));
  const pick = async () => {
    setBusy(true);
    try {
      const { path: p } = await post<{ path: string | null }>("/projects/pick-folder", {});
      if (p) chosen(p);
    } catch {
      // No dialog on this system: its folders are listed here.
      setBrowse(true);
    } finally {
      setBusy(false);
    }
  };
  const create = async () => {
    setBusy(true);
    setError(undefined);
    try {
      const p = await post<Project>("/projects", { name: name.trim(), path: place === "folder" ? path.trim() : undefined });
      projectsChanged();
      onOpenChange(false);
      onMade(p);
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const ready = name.trim() && (place === "empty" || path.trim());
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-xl rounded-3xl">
        <DialogHeader><DialogTitle>New project</DialogTitle></DialogHeader>
        <form className="flex min-w-0 flex-col gap-4" onSubmit={(e) => (e.preventDefault(), ready && !busy && void create())}>
          <div className="grid gap-3 sm:grid-cols-2">
            {([["folder", <FolderOpenIcon key="f" />, "A folder of my computer", "The assistant reads and changes its files, where they are"], ["empty", <FolderPlusIcon key="e" />, "An empty folder", "Made by the app; files are added later"]] as const).map(([id, icon, label, about]) => (
              <button type="button" key={id} aria-pressed={place === id} onClick={() => setPlace(id)} className={cn("flex flex-col items-start gap-1.5 rounded-2xl border p-4 text-left hover:bg-muted [&_svg]:size-5", place === id && "border-foreground/50 bg-muted/60")}>
                {icon}<span className="text-[14px] font-semibold">{label}</span><span className="text-[12.5px] text-muted-foreground">{about}</span>
              </button>
            ))}
          </div>
          {place === "folder" && (
            <div className="flex min-w-0 flex-col gap-2">
              <div className="flex gap-2">
                <input className="input min-w-0 flex-1 font-mono text-[12.5px]" aria-label="Folder" value={path} onChange={(e) => setPath(e.target.value)} onBlur={() => path.trim() && !name && chosen(path.trim())} placeholder="C:\Users\me\Documents\Sales" />
                <Button type="button" variant="outline" disabled={busy} onClick={() => void pick()}>Choose…</Button>
              </div>
              {browse && <Browse onChoose={chosen} />}
            </div>
          )}
          <label className="flex flex-col gap-1.5"><span className="label">Name</span><input className="input" value={name} onChange={(e) => setName(e.target.value)} placeholder="Sales 2026" /></label>
          {error && <ErrorBox>{error}</ErrorBox>}
          <Button type="submit" variant="dark" className="self-end" disabled={!ready || busy}>{busy && <Loader2Icon className="animate-spin" />} Create the project</Button>
        </form>
      </DialogContent>
    </Dialog>
  );
}

const KINDS = [["report", "Reports"], ["dataset", "Semantic models"], ["resource", "Documents"]] as const;
type Named = { id: number; name: string };
const listOf = (text: string | null) => [...(text ?? "").matchAll(/\w+:\d+/g)].map((m) => m[0]);

/** What of the Library this project uses: every item checked but those taken out, a star on those to use first. */
function LibraryAccess({ excluded, favorites, onChange }: { excluded: string[]; favorites: string[]; onChange: (v: { excluded: string[]; favorites: string[] }) => void }) {
  const reports = useRows<Named>("report", { kind: "library" }, { limit: 1000 }).rows;
  const datasets = useRows<Named>("dataset", undefined, { limit: 1000 }).rows;
  const resources = useRows<Named>("resource", undefined, { limit: 1000 }).rows;
  const rows = { report: reports, dataset: datasets, resource: resources };
  const [q, setQ] = useState("");
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  if (KINDS.every(([k]) => rows[k] && !rows[k].length)) return <div className="text-[13px] text-muted-foreground">The Library is empty: reports, models and documents are added there.</div>;
  const set = (ids: string[], on: boolean) => onChange({ excluded: on ? excluded.filter((x) => !ids.includes(x)) : [...new Set([...excluded, ...ids])], favorites: on ? favorites : favorites.filter((x) => !ids.includes(x)) });
  return (
    <div className="flex min-w-0 flex-col gap-2">
      <span className="text-[12.5px] text-muted-foreground">The assistant uses what is checked, and what is added to the Library later. The star: to use first.</span>
      <input className="input" value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search the Library" aria-label="Search the Library" />
      <div className="max-h-[42vh] overflow-y-auto rounded-xl border p-1.5">
        {KINDS.map(([kind, label]) => {
          const list = (rows[kind] ?? []).filter((r) => words.every((w) => r.name.toLowerCase().includes(w)));
          if (!list.length) return null;
          const ids = list.map((r) => `${kind}:${r.id}`);
          const off = ids.filter((x) => excluded.includes(x)).length;
          return (
            <div key={kind} role="group" aria-label={label}>
              <label className="flex cursor-pointer items-center gap-2.5 px-2 pt-2 pb-1 text-[12px] font-medium text-muted-foreground"><input type="checkbox" className="size-4 accent-[var(--primary)]" checked={!off} ref={(el) => void (el && (el.indeterminate = off > 0 && off < ids.length))} onChange={(e) => set(ids, e.target.checked)} /> {label} <span className="font-normal">{list.length - off} of {list.length}</span></label>
              {list.map((r) => {
                const id = `${kind}:${r.id}`;
                const on = !excluded.includes(id);
                const star = favorites.includes(id);
                return (
                  <div key={id} className="flex items-center rounded-lg pr-1 hover:bg-muted">
                    <label className="flex min-w-0 flex-1 cursor-pointer items-center gap-2.5 px-2 py-1 text-[13px]"><input type="checkbox" className="size-4 shrink-0 accent-[var(--primary)]" checked={on} onChange={(e) => set([id], e.target.checked)} /> <span className={cn("truncate", !on && "text-muted-foreground")}>{r.name}</span></label>
                    <button type="button" aria-pressed={star} disabled={!on} title="Use first" aria-label={`Use ${r.name} first`} onClick={() => onChange({ excluded, favorites: star ? favorites.filter((x) => x !== id) : [...favorites, id] })} className="rounded p-1 text-muted-foreground disabled:opacity-0"><StarIcon className={cn("size-4", star && "fill-primary text-primary")} /></button>
                  </div>
                );
              })}
            </div>
          );
        })}
      </div>
    </div>
  );
}

type Settings = Partial<Pick<Project, "name" | "instructions" | "favorites" | "excluded" | "commands">>;
/** Saved as it is changed: a text a moment after its last letter, and when the panel closes. */
function useSaved(id: number) {
  const waiting = useRef<Settings>({});
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const flush = useCallback(() => {
    clearTimeout(timer.current);
    const change = waiting.current;
    waiting.current = {};
    if (Object.keys(change).length) void patch(`/projects/${id}`, change).then(projectsChanged, (e) => toast.error(errorText(e)));
  }, [id]);
  useEffect(() => flush, [flush]);
  return useCallback((change: Settings, wait = 0) => ((waiting.current = { ...waiting.current, ...change }), clearTimeout(timer.current), wait ? (timer.current = setTimeout(flush, wait)) : flush()), [flush]);
}

type SettingsTab = "general" | "library" | "teams";
/** A folder's settings: a project's, or a conversation's own folder (without a name nor Teams chats). */
export function ProjectSettings({ project, start = "general", onOpenChange, onDeleted }: { project: Project; start?: SettingsTab; onOpenChange: (o: boolean) => void; onDeleted: () => void }) {
  const own = project.kind === "project";
  const [tab, setTab] = useState<SettingsTab>(start);
  const [name, setName] = useState(project.name);
  const [instructions, setInstructions] = useState(project.instructions ?? "");
  const [commands, setCommands] = useState(!!project.commands);
  const [library, setLibrary] = useState({ excluded: listOf(project.excluded), favorites: listOf(project.favorites) });
  const [busy, setBusy] = useState(false);
  const save = useSaved(project.id);
  const remove = async () => {
    if (!confirm(project.managed ? `Delete "${project.name}", its conversations and its files? (The files go to the app's trash.)` : `Remove "${project.name}" and its conversations from the app? Its folder stays on your computer.`)) return;
    setBusy(true);
    try {
      await del(`/projects/${project.id}`);
      projectsChanged();
      onOpenChange(false);
      onDeleted();
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const tabs: { id: SettingsTab; label: string }[] = [{ id: "general", label: "General" }, { id: "library", label: "Library" }, ...(own ? [{ id: "teams" as const, label: "Teams" }] : [])];
  return (
    <Dialog open onOpenChange={onOpenChange}>
      <DialogContent className="max-w-2xl content-start rounded-3xl sm:min-h-[560px]">
        <DialogHeader><DialogTitle>{own ? "Project settings" : "Settings of this conversation's folder"}</DialogTitle></DialogHeader>
        <Pills value={tab} onChange={setTab} options={tabs} />
        {tab === "general" && (
          <div className="flex min-w-0 flex-col gap-5">
            {own && <label className="flex flex-col gap-1.5"><span className="label">Name</span><input className="input" value={name} onChange={(e) => (setName(e.target.value), e.target.value.trim() && save({ name: e.target.value.trim() }, 700))} /></label>}
            <label className="flex flex-col gap-1.5"><span className="label">General instructions</span><textarea className="input h-auto py-2" rows={6} value={instructions} onChange={(e) => (setInstructions(e.target.value), save({ instructions: e.target.value.trim() || null }, 700))} placeholder="Given to the assistant in every conversation of this project: context, rules, names, the way to write…" /></label>
            <label className="flex cursor-pointer items-start gap-3 rounded-2xl border p-4"><Switch className="mt-0.5" checked={commands} onCheckedChange={(v) => (setCommands(v), save({ commands: v ? 1 : 0 }))} /><span className="min-w-0"><span className="block text-[14px] font-medium">Terminal commands</span><span className="block text-[12.5px] text-muted-foreground">Lets the assistant run scripts and commands in this folder (Python, JavaScript, a terminal). They can do anything you can on this computer: each one is asked first, unless Settings › AI allows them.</span></span></label>
            <div className="flex flex-col gap-1"><span className="label">Folder</span><span className="font-mono text-[12px] break-all text-muted-foreground">{project.path}</span></div>
            {own && <Button variant="ghost" className="self-start text-destructive" disabled={busy} onClick={() => void remove()}>{project.managed ? "Delete the project" : "Remove from the app"}</Button>}
          </div>
        )}
        {tab === "library" && <LibraryAccess {...library} onChange={(v) => (setLibrary(v), save({ excluded: v.excluded.join(", ") || null, favorites: v.favorites.join(", ") || null }))} />}
        {tab === "teams" && own && <ProjectTeams project={project.id} />}
      </DialogContent>
    </Dialog>
  );
}
