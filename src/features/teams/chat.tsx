/**
 * A Teams chat linked to a project: its messages as Teams has them, read only (one writes in Teams), and a switch for
 * the assistant's answers in this chat.
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { useNavigate } from "@tanstack/react-router";
import { FolderIcon, Loader2Icon, PaperclipIcon, Settings2Icon } from "lucide-react";
import { toast } from "sonner";
import type { ChatMessage, LinkedChat } from "@shared/messenger";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Switch } from "@/components/ui/switch";
import { ProjectSettings } from "@/features/projects/dialogs";
import { errorText, get, patch } from "@/lib/api";
import { useProject } from "@/lib/projects";
import { teamsChanged } from "@/lib/teams";
import { cn } from "@/lib/utils";
import { TeamsHtml } from "./message";

type Page = { chat: LinkedChat; messages: ChatMessage[] };
const day = (at: string) => new Date(at).toLocaleDateString(undefined, { weekday: "long", day: "numeric", month: "long" });
const initials = (name: string) => name.split(/[\s,]+/).filter(Boolean).slice(0, 2).map((w) => w[0]!.toUpperCase()).join("") || "?";

export function TeamsChat({ id }: { id: number }) {
  const navigate = useNavigate();
  const [chat, setChat] = useState<LinkedChat>();
  const [messages, setMessages] = useState<ChatMessage[]>();
  const [error, setError] = useState<string>();
  const [older, setOlder] = useState<"more" | "busy" | "none">("more");
  const [editing, setEditing] = useState(false);
  const { project } = useProject(chat?.projectId);
  const scroller = useRef<HTMLDivElement>(null);
  // At the end: the new messages are followed; older ones added above keep the place.
  const stuck = useRef(true);
  const from = useRef<number>(undefined);

  const read = useCallback(
    () =>
      get<Page>(`/teams/chats/${id}`).then(
        (p) => {
          setChat(p.chat);
          setError(undefined);
          setMessages((was) => {
            // The latest ones as they are now (edited, removed), after the older ones already read.
            const first = p.messages[0]?.at;
            const next = [...(was ?? []).filter((m) => first && m.at < first), ...p.messages];
            return JSON.stringify(was) === JSON.stringify(next) ? was : next;
          });
        },
        (e) => setError(errorText(e)),
      ),
    [id],
  );
  useEffect(() => {
    void read();
    const t = setInterval(() => !document.hidden && void read(), 6000);
    return () => clearInterval(t);
  }, [read]);
  useLayoutEffect(() => {
    const el = scroller.current;
    if (!el) return;
    if (from.current !== undefined) (el.scrollTop += el.scrollHeight - from.current), (from.current = undefined);
    else if (stuck.current) el.scrollTop = el.scrollHeight;
  }, [messages]);
  const readOlder = async () => {
    if (!messages?.length) return;
    setOlder("busy");
    try {
      const p = await get<Page>(`/teams/chats/${id}?before=${encodeURIComponent(messages[0].at)}`);
      from.current = scroller.current?.scrollHeight;
      setMessages((m) => [...p.messages.filter((x) => !m?.some((y) => y.id === x.id)), ...(m ?? [])]);
      setOlder(p.messages.length ? "more" : "none");
    } catch (e) {
      setOlder("more");
      toast.error(errorText(e));
    }
  };
  const answer = async (enabled: boolean) => {
    try {
      setChat(await patch<LinkedChat>(`/teams/chats/${id}`, { enabled }));
      teamsChanged();
    } catch (e) {
      toast.error(errorText(e));
    }
  };

  if (error && !messages && !chat) return <Empty title="This Teams chat cannot be shown"><ErrorBox>{error}</ErrorBox><Button variant="outline" size="sm" className="mt-3" onClick={() => void read()}>Try again</Button></Empty>;
  return (
    <div className="flex h-full min-w-0 flex-col">
      <header className="flex min-h-12 shrink-0 items-center gap-1.5 border-b px-3 py-1.5">
        {project && <button className="flex min-w-0 shrink items-center gap-1.5 rounded-lg px-1.5 py-1 text-[13.5px] text-muted-foreground hover:bg-muted hover:text-foreground" title={project.path} onClick={() => void navigate({ to: "/", search: { p: project.id } })}><FolderIcon className="size-4 shrink-0" /> <span className="truncate">{project.name}</span></button>}
        {project && <span className="text-muted-foreground">/</span>}
        <span className="min-w-0 flex-1 truncate px-1 text-[13.5px] font-medium text-[var(--teams)]">{chat?.name}</span>
        {chat?.answering && <span className="flex shrink-0 items-center gap-1.5 text-[12.5px] text-muted-foreground"><Loader2Icon className="size-3.5 animate-spin" /> Answering…</span>}
        {chat && <label className="flex shrink-0 cursor-pointer items-center gap-2 px-2 text-[13px]"><span className="max-sm:hidden">{chat.enabled ? "Answers on" : "Answers off"}</span><Switch aria-label="Answers in this chat" checked={chat.enabled} onCheckedChange={(v) => void answer(v)} /></label>}
        <Button variant="ghost" size="icon-sm" title="Project settings" aria-label="Project settings" disabled={!project} onClick={() => setEditing(true)}><Settings2Icon /></Button>
      </header>
      {(chat?.error || (error && messages)) && <div className="px-4 pt-3"><ErrorBox>{chat?.error ?? error}</ErrorBox></div>}
      <div
        ref={scroller}
        className="min-h-0 flex-1 overflow-y-auto"
        onScroll={(e) => void (stuck.current = e.currentTarget.scrollHeight - e.currentTarget.scrollTop - e.currentTarget.clientHeight < 80)}
      >
        {!messages ? (
          <div className="flex h-full items-center justify-center"><Loader2Icon className="size-5 animate-spin text-muted-foreground" /></div>
        ) : (
          <div className="mx-auto flex w-full max-w-3xl flex-col gap-1.5 px-5 pt-4 pb-6">
            {older !== "none" && messages.length > 0 && <Button variant="ghost" size="sm" className="self-center text-muted-foreground" disabled={older === "busy"} onClick={() => void readOlder()}>{older === "busy" && <Loader2Icon className="animate-spin" />} Older messages</Button>}
            {!messages.length && <Empty title="No message yet" />}
            {messages.map((m, i) => {
              const before = messages[i - 1];
              const newDay = !before || day(before.at) !== day(m.at);
              const same = !newDay && before.from === m.from && before.assistant === m.assistant && Date.parse(m.at) - Date.parse(before.at) < 5 * 60_000;
              return (
                <div key={m.id} className="flex flex-col">
                  {newDay && <div className="py-3 text-center text-[12px] text-muted-foreground">{day(m.at)}</div>}
                  <div className={cn("flex max-w-[88%] gap-2.5", m.mine ? "self-end" : "self-start", !same && !newDay && "mt-2.5")}>
                    {!m.mine && <span aria-hidden className={cn("mt-5 flex size-8 shrink-0 items-center justify-center rounded-full bg-[color-mix(in_srgb,var(--teams)_16%,transparent)] text-[11.5px] font-semibold text-[var(--teams)]", same && "invisible mt-0 h-0")}>{initials(m.from)}</span>}
                    <div className="flex min-w-0 flex-col">
                      {!same && <div className={cn("px-1 pb-0.5 text-[11.5px] text-muted-foreground", m.mine && "text-right")}>{m.mine ? "" : `${m.from || "?"} · `}{new Date(m.at).toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit" })}{m.edited ? " · Edited" : ""}</div>}
                      <div className={cn("min-w-0 rounded-2xl px-3.5 py-2 text-[14px]", m.mine ? "bg-[color-mix(in_srgb,var(--teams)_14%,var(--card))]" : "bg-muted")}>
                        {m.quote && <div className="mb-1.5 rounded-lg border-l-3 border-[var(--teams)] bg-background/60 px-2.5 py-1 text-[12.5px]"><div className="font-medium">{m.quote.from}</div><div className="line-clamp-2 text-muted-foreground">{m.quote.text}</div></div>}
                        <TeamsHtml html={m.html} picture={(content) => `/api/teams/chats/${id}/picture?message=${encodeURIComponent(m.id)}&content=${encodeURIComponent(content)}`} />
                        {m.files.map((f, k) => (
                          <a key={k} href={f.url} target="_blank" rel="noreferrer" className={cn("mt-1.5 flex w-fit max-w-full items-center gap-2 rounded-lg border bg-card px-2.5 py-1.5 text-[13px]", f.url && "hover:bg-muted")}><PaperclipIcon className="size-3.5 shrink-0 text-muted-foreground" /><span className="truncate">{f.name}</span></a>
                        ))}
                      </div>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
      <div className="shrink-0 border-t px-4 py-2.5 text-center text-[12.5px] text-muted-foreground">Read only: write in Teams. {chat && (chat.enabled ? "The assistant answers the new messages, in your name." : "The assistant does not answer here.")}</div>
      {editing && project && <ProjectSettings project={project} start="teams" onOpenChange={setEditing} onDeleted={() => void navigate({ to: "/", search: {} })} />}
    </div>
  );
}
