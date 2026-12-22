/** A project made (a folder of the computer, or an empty one of the app) and its settings. */
import { useEffect, useState } from "react";
import { ArrowUpIcon, FolderIcon, FolderOpenIcon, FolderPlusIcon, Loader2Icon, StarIcon } from "lucide-react";
import { toast } from "sonner";
import { ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogHeader, DialogTitle } from "@/components/ui/dialog";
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

const FAVORITES = [["report", "Reports"], ["dataset", "Semantic models"], ["resource", "Documents"]] as const;
type Named = { id: number; name: string; kind?: string };

function Favorites({ value, onChange }: { value: string[]; onChange: (v: string[]) => void }) {
  const reports = useRows<Named>("report", { kind: "library" }, { limit: 1000 }).rows;
  const datasets = useRows<Named>("dataset", undefined, { limit: 1000 }).rows;
  const resources = useRows<Named>("resource", undefined, { limit: 1000 }).rows;
  const rows = { report: reports, dataset: datasets, resource: resources };
  const [q, setQ] = useState("");
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  const any = FAVORITES.some(([k]) => rows[k]?.length);
  if (!any) return <div className="text-[13px] text-muted-foreground">The Library is empty: reports, models and documents are added there.</div>;
  return (
    <div className="flex flex-col gap-2">
      <input className="input" value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search the Library" />
      <div className="max-h-56 overflow-y-auto rounded-xl border p-1.5">
        {FAVORITES.map(([kind, label]) => {
          const list = (rows[kind] ?? []).filter((r) => words.every((w) => r.name.toLowerCase().includes(w)));
          return list.length ? (
            <div key={kind}>
              <div className="px-2 pt-1.5 pb-0.5 text-[11.5px] font-medium text-muted-foreground">{label}</div>
              {list.map((r) => {
                const id = `${kind}:${r.id}`;
                const on = value.includes(id);
                return <button type="button" key={id} aria-pressed={on} onClick={() => onChange(on ? value.filter((v) => v !== id) : [...value, id])} className="flex w-full items-center gap-2 rounded-lg px-2 py-1 text-left text-[13px] hover:bg-muted"><StarIcon className={cn("size-4 shrink-0 text-muted-foreground", on && "fill-primary text-primary")} /> <span className="truncate">{r.name}</span></button>;
              })}
            </div>
          ) : null;
        })}
      </div>
    </div>
  );
}

export function ProjectSettings({ project, onOpenChange, onDeleted }: { project: Project; onOpenChange: (o: boolean) => void; onDeleted: () => void }) {
  const [name, setName] = useState(project.name);
  const [instructions, setInstructions] = useState(project.instructions ?? "");
  const [favorites, setFavorites] = useState([...(project.favorites ?? "").matchAll(/\w+:\d+/g)].map((m) => m[0]));
  const [busy, setBusy] = useState(false);
  const run = async (job: () => Promise<unknown>, done: () => void) => {
    setBusy(true);
    try {
      await job();
      projectsChanged();
      done();
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const remove = () =>
    confirm(project.managed ? `Delete "${project.name}", its conversations and its files? (The files go to the app's trash.)` : `Remove "${project.name}" and its conversations from the app? Its folder stays on your computer.`) &&
    void run(() => del(`/projects/${project.id}`), () => (onOpenChange(false), onDeleted()));
  return (
    <Dialog open onOpenChange={onOpenChange}>
      <DialogContent className="max-h-[90vh] max-w-xl overflow-y-auto rounded-3xl">
        <DialogHeader><DialogTitle>Project settings</DialogTitle></DialogHeader>
        <div className="flex min-w-0 flex-col gap-4">
          <label className="flex flex-col gap-1.5"><span className="label">Name</span><input className="input" value={name} onChange={(e) => setName(e.target.value)} /></label>
          <div className="flex flex-col gap-1"><span className="label">Folder</span><span className="font-mono text-[12px] break-all text-muted-foreground">{project.path}</span></div>
          <label className="flex flex-col gap-1.5"><span className="label">Instructions</span><textarea className="input h-auto py-2" rows={5} value={instructions} onChange={(e) => setInstructions(e.target.value)} placeholder="Given to the assistant in every conversation of this project: context, rules, names, the way to write…" /></label>
          <div className="flex flex-col gap-1.5"><span className="label">Library items to use first</span><Favorites value={favorites} onChange={setFavorites} /></div>
          <div className="flex items-center gap-2">
            <Button variant="ghost" className="text-destructive" disabled={busy} onClick={remove}>{project.managed ? "Delete the project" : "Remove from the app"}</Button>
            <div className="flex-1" />
            <Button variant="dark" disabled={busy || !name.trim()} onClick={() => void run(() => patch(`/projects/${project.id}`, { name: name.trim(), instructions: instructions.trim() || null, favorites: favorites.join(", ") || null }), () => onOpenChange(false))}>Save</Button>
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
}
