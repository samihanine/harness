/**
 * A project's Teams: the chats linked to it (each answered or only shown), how many answers an hour, and how the
 * assistant takes part. What it knows is the project's: its instructions, its Library items. Saved as it is changed.
 */
import { useCallback, useEffect, useState } from "react";
import { ChevronRightIcon, DownloadIcon, Loader2Icon, RotateCcwIcon, XIcon } from "lucide-react";
import { toast } from "sonner";
import type { MessengerCapabilities, MessengerConfig } from "@shared/messenger";
import { ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Switch } from "@/components/ui/switch";
import { download, errorText, get, post } from "@/lib/api";
import { teamsChanged } from "@/lib/teams";
import { cn } from "@/lib/utils";

type Log = { at: string; chat?: string; from: string; text: string; reply?: string; skipped?: string; error?: string; notes?: string[] };
type Status = { id: string; projectId?: number; config: MessengerConfig; log: Log[]; status?: string; live: { answering: boolean; used: number; limit: number; resetsAt?: string } };

const CAPABILITIES: [keyof MessengerCapabilities, string, string][] = [
  ["dax", "Figures", "Queries the semantic models"],
  ["files", "The project's files", "Reads them: anyone in the linked chats may ask what they say"],
  ["excel", "Excel", "Makes and sends workbooks"],
  ["powerpoint", "PowerPoint", "Makes and sends presentations"],
  ["powerbi", "Power BI", "Makes and sends reports and their pictures"],
  ["gif", "GIFs", "Its mascot's"],
];

export function ProjectTeams({ project }: { project: number }) {
  const [s, setS] = useState<Status | null>();
  const [link, setLink] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string>();
  const [more, setMore] = useState(false);
  const load = useCallback(() => get<Status[]>("/teams/list").then((l) => setS(l.find((x) => x.projectId === project) ?? null), (e) => setError(errorText(e))), [project]);
  useEffect(() => {
    void load();
    const t = setInterval(() => void load(), 5000);
    return () => clearInterval(t);
  }, [load]);
  const save = (patch: Partial<MessengerConfig>) =>
    s && post<Status>(`/teams?id=${s.id}`, patch).then((x) => (setS(x), teamsChanged()), (e) => (toast.error(errorText(e)), void load()));
  const add = async () => {
    setBusy(true);
    setError(undefined);
    try {
      const of = s ?? (await post<Status>("/teams/create", { projectId: project }));
      setS(await post<Status>(`/teams/chat?id=${of.id}`, { link: link.trim() }));
      setLink("");
      teamsChanged();
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  const c = s?.config;
  const minutes = s?.live.resetsAt ? Math.max(1, Math.ceil((Date.parse(s.live.resetsAt) - Date.now()) / 60_000)) : 0;
  return (
    <div className="flex min-w-0 flex-col gap-5">
      <div className="flex flex-col gap-2">
        <span className="label">Linked Teams chats</span>
        <span className="text-[12.5px] text-muted-foreground">Shown in the project, in violet, above its conversations. Where answers are on, the assistant answers the new messages in your name, with this project's instructions and Library.</span>
        {c?.chats.map((chat) => (
          <div key={chat.id} className="flex items-center gap-3 rounded-xl border px-3 py-2">
            <span className="min-w-0 flex-1 truncate text-[14px] font-medium text-[var(--teams)]">{chat.name ?? "Teams chat"}</span>
            <label className="flex cursor-pointer items-center gap-2 text-[12.5px] text-muted-foreground">{chat.enabled ? "Answers on" : "Answers off"}<Switch aria-label={`Answers in ${chat.name ?? "this chat"}`} checked={!!chat.enabled} onCheckedChange={(enabled) => void save({ chats: c.chats.map((x) => (x.id === chat.id ? { ...x, enabled } : x)) })} /></label>
            <Button variant="ghost" size="icon-sm" title="Unlink" aria-label={`Unlink ${chat.name ?? "this chat"}`} onClick={() => void save({ chats: c.chats.filter((x) => x.id !== chat.id) })}><XIcon /></Button>
          </div>
        ))}
        <form className="flex gap-2" onSubmit={(e) => (e.preventDefault(), link.trim() && !busy && void add())}>
          <input className="input min-w-0 flex-1" aria-label="Link of a Teams chat" placeholder="Link of a chat (in Teams: right-click it › Copy link)" value={link} onChange={(e) => setLink(e.target.value)} />
          <Button type="submit" variant="outline" disabled={!link.trim() || busy}>{busy && <Loader2Icon className="animate-spin" />} Link</Button>
        </form>
        {error && <ErrorBox>{error}</ErrorBox>}
        {s?.status?.startsWith("error") && <ErrorBox>{s.status}</ErrorBox>}
        {s?.status?.startsWith("Microsoft limits") && <p className="text-[12.5px] text-muted-foreground">{s.status}</p>}
      </div>
      {s && c && (
        <>
          <div className="flex flex-col gap-2" key={s.id}>
            <span className="label">Rate limit</span>
            <div className="flex flex-wrap items-center gap-2 text-[13.5px]">
              At most <input type="number" min={1} max={1000} aria-label="Answers an hour" className="input w-20" defaultValue={c.maxPerHour} onBlur={(e) => Number(e.target.value) !== c.maxPerHour && void save({ maxPerHour: Math.min(1000, Math.max(1, Math.round(Number(e.target.value)) || 20)) })} /> answers an hour, all chats together
              <span className={cn("text-[12.5px] text-muted-foreground", s.live.used >= s.live.limit && "text-destructive")}>({s.live.used} used{s.live.used >= s.live.limit && minutes ? `, the next one in ${minutes} min` : ""})</span>
              {s.live.used > 0 && <Button variant="ghost" size="sm" onClick={() => void post<Status>(`/teams/reset-limit?id=${s.id}`, {}).then(setS, (e) => toast.error(errorText(e)))}><RotateCcwIcon /> Reset</Button>}
            </div>
          </div>
          <div className="flex flex-col gap-2">
            <span className="label">What it may do in the chats</span>
            <div className="grid gap-x-6 gap-y-2.5 sm:grid-cols-2">
              {CAPABILITIES.map(([key, label, about]) => (
                <label key={key} className="flex min-w-0 cursor-pointer items-start gap-3"><Switch className="mt-0.5" checked={c.capabilities[key]} onCheckedChange={(v) => void save({ capabilities: { ...c.capabilities, [key]: v } })} /><span className="min-w-0"><span className="block text-[13.5px]">{label}</span><span className="block text-[12px] text-muted-foreground">{about}</span></span></label>
              ))}
            </div>
          </div>
          <div className="flex flex-col gap-3 border-t pt-3">
            <button type="button" aria-expanded={more} onClick={() => setMore(!more)} className="flex items-center gap-1.5 self-start text-[13.5px] font-medium"><ChevronRightIcon className={cn("size-4 transition-transform", more && "rotate-90")} /> More: its name, when it answers, what it did</button>
            {more && (
              <div key={s.id} className="flex min-w-0 flex-col gap-3">
                <label className="flex flex-col gap-1.5"><span className="label">Name (its signature, and how people call it)</span><input className="input" defaultValue={c.name} onBlur={(e) => e.target.value.trim() && e.target.value.trim() !== c.name && void save({ name: e.target.value.trim() })} /></label>
                <div className="flex flex-wrap gap-3 text-[13px]">
                  <label className="flex min-w-0 flex-1 flex-col gap-1.5">Answers
                    <select className="input" value={c.mode} onChange={(e) => void save({ mode: e.target.value as MessengerConfig["mode"] })}><option value="all">every message</option><option value="mentions">when its name is written</option><option value="relevant">what concerns it</option></select>
                  </label>
                  <label className="flex min-w-0 flex-1 flex-col gap-1.5">From
                    <select className="input" value={c.audience} onChange={(e) => void save({ audience: e.target.value as MessengerConfig["audience"] })}><option value="all">everyone</option><option value="self">only me</option></select>
                  </label>
                  <label className="flex flex-col gap-1.5">Looks every (seconds)
                    <input type="number" min={2} className="input w-28" defaultValue={c.checkSeconds} onBlur={(e) => Number(e.target.value) !== c.checkSeconds && void save({ checkSeconds: Math.min(3600, Math.max(2, Math.round(Number(e.target.value)) || 8)) })} />
                  </label>
                </div>
                <label className="flex flex-col gap-1.5"><span className="label">Who it is</span><textarea className="input h-auto py-2" rows={2} defaultValue={c.description} onBlur={(e) => e.target.value !== c.description && void save({ description: e.target.value })} /></label>
                <label className="flex flex-col gap-1.5"><span className="label">Instructions for Teams only</span><textarea className="input h-auto py-2" rows={3} defaultValue={c.instructions} placeholder="Added to the project's instructions" onBlur={(e) => e.target.value !== c.instructions && void save({ instructions: e.target.value })} /></label>
                <div className="flex items-center gap-2"><span className="label flex-1">Activity</span><Button variant="ghost" size="sm" onClick={() => void get(`/teams/history?id=${s.id}`).then((h) => download(new Blob([JSON.stringify(h, null, 2)], { type: "application/json" }), "teams-history.json"), (e) => toast.error(errorText(e)))}><DownloadIcon /> Download</Button></div>
                <div className="flex max-h-64 flex-col gap-1.5 overflow-y-auto">
                  {!s.log.length && <span className="text-[13px] text-muted-foreground">Nothing yet.</span>}
                  {s.log.map((l, i) => <div key={i} className="rounded-xl border px-3 py-2 text-[12.5px]"><div className="text-muted-foreground">{new Date(l.at).toLocaleString()}{l.chat ? ` · ${l.chat}` : ""} · {l.from}</div><div>{l.text}</div>{l.reply && <div className="whitespace-pre-wrap">🤖 {l.reply}</div>}{l.skipped && <div className="text-muted-foreground">No answer: {l.skipped}</div>}{l.error && <div className="text-destructive">{l.error}</div>}{l.notes?.map((n, k) => <div key={k} className="text-muted-foreground">{n}</div>)}</div>)}
                </div>
              </div>
            )}
          </div>
        </>
      )}
    </div>
  );
}
