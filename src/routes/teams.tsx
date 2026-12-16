/**
 * Teams: the assistant of one or several of the user's Teams chats (groups or one-to-one chats), with one shared configuration and hourly limit. Its name, description
 * and instructions, what it may use (documents, reports, models), when it answers (whatever concerns it, or when
 * named), at most how often; on / off; what it did. The mascot's GIFs it sends are drawn by the server when first asked for.
 */
import { useEffect, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { BotIcon, CheckIcon, Loader2Icon, DownloadIcon, RotateCcwIcon, SparklesIcon } from "lucide-react";
import { toast } from "sonner";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker } from "@/components/pickers";
import { Empty, ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Switch } from "@/components/ui/switch";
import { download, errorText, get, post } from "@/lib/api";
import { useRows, type DatasetRow, type ReportRow, type ResourceRow } from "@/lib/db";
import { cn } from "@/lib/utils";
import { useChat } from "@/lib/chat";
import { screenSearch, useItemParam } from "@/lib/params";
import type { MessengerCapabilities, MessengerConfig } from "@shared/messenger";

export const Route = createFileRoute("/teams")({ component: Teams, validateSearch: screenSearch });

type Config = MessengerConfig;
type Log = { at: string; chat?: string; from: string; text: string; reply?: string; gif?: string; skipped?: string; error?: string; gifAsked?: string; notes?: string[]; trace?: { tool: string; status: string }[] };
type Live = { lastCheck?: string; answering: boolean; used: number; limit: number; resetsAt?: string };
type Status = { id: string; config: Config; log: Log[]; status?: string; lastMessage?: { at: string; text: string; gif?: string; files?: string[] }; live: Live };

/** Live indicators: the last look at the chat, whether an answer is being prepared, the hourly limit. */
function Indicators({ live, on, onReset }: { live: Live; on: boolean; onReset: () => void }) {
  const [now, setNow] = useState(Date.now());
  useEffect(() => {
    const t = setInterval(() => setNow(Date.now()), 1000);
    return () => clearInterval(t);
  }, []);
  const full = live.used >= live.limit;
  const minutes = live.resetsAt ? Math.max(1, Math.ceil((Date.parse(live.resetsAt) - now) / 60_000)) : 0;
  const box = "flex flex-1 flex-col gap-1 rounded-2xl border bg-card px-4 py-3";
  return (
    <div className="flex flex-wrap gap-3">
      <div className={box}>
        <div className="text-[11.5px] text-muted-foreground">State</div>
        <div className="flex items-center gap-2 text-[14px] font-medium">
          {!on ? <><span className="size-2 rounded-full bg-muted-foreground/40" /> Off</> : live.answering ? <><Loader2Icon className="size-4 animate-spin" /> Answering…</> : <><span className="size-2 rounded-full bg-success" /> Watching</>}
        </div>
      </div>
      <div className={box}>
        <div className="text-[11.5px] text-muted-foreground">Hourly limit</div>
        <Button variant="outline" size="sm" className="self-start" disabled={!live.used} onClick={onReset}><RotateCcwIcon /> Reset the limit</Button>
      </div>
      <div className={box}>
        <div className="text-[11.5px] text-muted-foreground">Answers this hour</div>
        <div className={cn("text-[14px] font-medium", full && "text-destructive")}>{live.used} / {live.limit}{full && minutes ? <span className="ml-2 text-[12px] font-normal">next one in {minutes} min</span> : null}</div>
        <div className="h-1.5 overflow-hidden rounded-full bg-muted"><div className={cn("h-full rounded-full", full ? "bg-destructive" : "bg-foreground")} style={{ width: `${Math.min(100, (live.used / Math.max(1, live.limit)) * 100)}%` }} /></div>
      </div>
    </div>
  );
}

type Message = { id: string; at: string; from: string; mine: boolean; text: string };

/** The latest messages of the chosen chat (oldest first, refreshed every few seconds). */
function Messages({ chatId, messengerId }: { chatId: string; messengerId: string }) {
  const [messages, setMessages] = useState<Message[]>();
  const [error, setError] = useState<string>();
  useEffect(() => {
    setMessages(undefined);
    const read = () => get<Message[]>(`/teams/messages?id=${encodeURIComponent(messengerId)}&chat=${encodeURIComponent(chatId)}`).then((m) => (setMessages([...m].reverse()), setError(undefined)), (e) => setError(errorText(e)));
    void read();
    const t = setInterval(() => void read(), 8000);
    return () => clearInterval(t);
  }, [chatId, messengerId]);
  if (error && !messages) return <ErrorBox>{error}</ErrorBox>;
  if (!messages) return <div className="flex items-center gap-2 text-[13px] text-muted-foreground"><Loader2Icon className="size-4 animate-spin" /> Reading the messages…</div>;
  return (
    <div className="flex max-h-80 flex-col gap-2 overflow-y-auto rounded-xl border bg-background p-3">
      {messages.length === 0 && <div className="text-[13px] text-muted-foreground">No message yet.</div>}
      {messages.map((m) => (
        <div key={m.id} className={cn("flex max-w-[85%] flex-col rounded-2xl px-3 py-2 text-[13.5px]", m.mine ? "self-end bg-muted" : "self-start border")}>
          <div className="text-[11.5px] text-muted-foreground">{m.mine ? "You" : m.from || "?"} · {new Date(m.at).toLocaleString()}</div>
          <div className="whitespace-pre-wrap break-words">{m.text || "…"}</div>
        </div>
      ))}
    </div>
  );
}

function Card({ title, children, aside }: { title: string; children: React.ReactNode; aside?: React.ReactNode }) {
  return (
    <div className="flex flex-col gap-3 rounded-3xl border bg-card p-5">
      <div className="flex items-center gap-2">
        <div className="flex-1 text-[15px] font-semibold">{title}</div>
        {aside}
      </div>
      {children}
    </div>
  );
}

/** Checkable names (documents, reports, models). */
function Checks({ items, ids, onChange, empty }: { items: { id: number; name: string }[]; ids: number[]; onChange: (ids: number[]) => void; empty: string }) {
  if (!items.length) return <div className="text-[13px] text-muted-foreground">{empty}</div>;
  return (
    <div className="flex flex-wrap gap-1.5">
      {items.map((x) => {
        const on = ids.includes(x.id);
        return (
          <button key={x.id} onClick={() => onChange(on ? ids.filter((i) => i !== x.id) : [...ids, x.id])} className={cn("flex items-center gap-1.5 rounded-full border px-3 py-1 text-[13px]", on ? "border-foreground bg-foreground text-background" : "hover:bg-muted")}>
            {on && <CheckIcon className="size-3.5" />} {x.name}
          </button>
        );
      })}
    </div>
  );
}
function Teams() {
  const [all, setAll] = useState<Status[]>();
  const [id, setId] = useItemParam("teams:current");
  const s = all?.find((x) => x.id === id) ?? all?.[0];
  const [tab, setTab] = useState<"general" | "configuration" | "trigger">("general");
  const [link, setLink] = useState("");
  const [linkError, setLinkError] = useState<string>();
  const [checking, setChecking] = useState(false);
  const [shownChat, setShownChat] = useState<string>();
  const { rows: resources, error: projectError } = useRows<ResourceRow>("resource", undefined, { limit: 1000 });
  const { rows: reports, error: reportsError } = useRows<ReportRow>("report", { kind: "library" }, { limit: 1000 });
  const { rows: models, error: modelsError } = useRows<DatasetRow>("dataset", undefined, { limit: 1000 });
  const load = () => get<Status[]>("/teams/list").then(setAll, (e) => toast.error(errorText(e)));
  useEffect(() => {
    void load();
    const t = setInterval(() => void load(), 5000);
    return () => clearInterval(t);
  }, []);
  const saveFor = async (target: string, patch: Partial<Config>) => {
    try {
      const updated = await post<Status>(`/teams?id=${encodeURIComponent(target)}`, patch);
      setAll((previous) => previous?.map((x) => x.id === target ? updated : x));
    } catch (e) { toast.error(errorText(e)); }
  };
  const save = (patch: Partial<Config>) => s && saveFor(s.id, patch);
  const chat = useChat({
    screen: "teams", item: s ? { kind: "messenger", id: Number(s.id) } : undefined,
    onEffect: () => void load(),
  });
  const create = async () => {
    try {
      const created = await post<Status>("/teams/create", {});
      setAll((previous) => [...(previous ?? []), created]);
      setId(created.id);
      setTab("configuration");
    } catch (e) { toast.error(errorText(e)); }
  };
  const removeMessenger = async (target: string) => {
    try {
      await post("/teams/delete", { id: target });
      setAll((previous) => previous?.filter((x) => x.id !== target));
      if (target === s?.id) setId("");
    } catch (e) { toast.error(errorText(e)); }
  };
  const choose = async () => {
    setChecking(true);
    setLinkError(undefined);
    try {
      if (!s) return;
      const updated = await post<Status>(`/teams/chat?id=${encodeURIComponent(s.id)}`, { link });
      setAll((previous) => previous?.map((x) => x.id === s.id ? updated : x));
      setLink("");
    } catch (e) {
      setLinkError(errorText(e));
    } finally {
      setChecking(false);
    }
  };
  if (!all) return <Workspace screen="teams" title="Messager"><Loading /></Workspace>;
  if (!s) return (
    <Workspace screen="teams" title="Messager">
      <Empty icon={<BotIcon />} title="No messenger yet">
        <div className="flex flex-col items-center gap-3">An assistant that answers in one Teams chat, with the documents and models you choose.<Button onClick={() => void create()}><SparklesIcon /> New messenger</Button></div>
      </Empty>
    </Workspace>
  );
  const c = s.config;
  const reset = async () => {
    try {
      const updated = await post<Status>(`/teams/reset-limit?id=${encodeURIComponent(s.id)}`, {});
      setAll((previous) => previous?.map((x) => x.id === s.id ? updated : x));
    } catch (e) { toast.error(errorText(e)); }
  };
  const capability = (key: keyof MessengerCapabilities, enabled: boolean) => void save({ capabilities: { ...c.capabilities, [key]: enabled } });
  return (
    <Workspace screen="teams" title="Messager"
      item={<RowPicker rows={(all ?? []).map((x) => ({ id: Number(x.id), name: x.config.name, description: x.config.description }))} current={{ id: Number(s.id), name: c.name, description: c.description }} onSelect={(x) => setId(String(x))} onCreate={() => void create()} onDelete={(x) => void removeMessenger(String(x.id))} onRename={(x, name) => void saveFor(String(x.id), { name })} createLabel="New messenger" empty="No messenger" library="messenger" />}
      actions={<div className="flex items-center gap-2 text-[13px]"><span className={cn("size-2 rounded-full", c.enabled && c.chats.length ? "bg-success" : "bg-muted-foreground/40")} />{c.enabled ? (c.chats.length ? "On" : "Choose a chat") : "Off"}<Switch checked={c.enabled} onCheckedChange={(enabled) => void save({ enabled })} /></div>}
      tabs={[{ id: "general", label: "General" }, { id: "configuration", label: "Configuration" }, { id: "trigger", label: "Trigger" }]}
      tab={tab} onTab={setTab}
      chat={<ChatPanel chat={chat} screen="teams" itemLabel={(x) => all?.find((m) => m.id === x)?.config.name} suggestions={["Enable this messenger", "Only reply when its name is mentioned", "Limit it to 10 messages per hour"]} />}>
      <div key={s.id} className="mx-auto flex max-w-4xl flex-col gap-5 p-6">
        {tab === "general" && <>
        <Indicators live={s.live} on={c.enabled} onReset={() => void reset()} />
        {s.status?.startsWith("error") && <ErrorBox>{s.status}</ErrorBox>}
        <Card title="Last sent message">
          {s.lastMessage ? <div className="whitespace-pre-wrap">{s.lastMessage.text}{s.lastMessage.gif ? ` [GIF ${s.lastMessage.gif}]` : ""}{s.lastMessage.files?.length ? `\nAttachments: ${s.lastMessage.files.join(", ")}` : ""}<div className="text-muted-foreground">{new Date(s.lastMessage.at).toLocaleString()}</div></div> : "No message sent yet."}
        </Card>
        <Card title="Activity" aside={<Button variant="ghost" size="sm" onClick={async () => { try { download(await get(`/teams/history?id=${encodeURIComponent(s.id)}`), `messager-${s.id}-history.json`); } catch (e) { toast.error(errorText(e)); } }}><DownloadIcon /> Download history</Button>}>
          {!s.log.length && <div className="text-[13px] text-muted-foreground">Nothing yet.</div>}
          {s.log.map((l, i) => <div key={i} className="rounded-2xl border px-4 py-2.5 text-[13px]"><div className="text-muted-foreground">{new Date(l.at).toLocaleString()}{s.config.chats.length > 1 && l.chat ? ` · ${l.chat}` : ""} · {l.from}</div><div>{l.text}</div>{l.reply && <div className="whitespace-pre-wrap">🤖 {l.reply}</div>}{l.skipped && <div>No answer: {l.skipped}</div>}{l.error && <div className="text-destructive">{l.error}</div>}{l.notes?.map((n, k) => <div key={k}>{n}</div>)}</div>)}
        </Card>
        </>}
        {tab === "trigger" && <>
        <Card title="The chats">
          <div className="text-[12.5px] text-muted-foreground">The Teams chats (groups, one-to-one chats, or your own chat) this assistant takes part in, each given by its link: it is checked before it is kept. They all share its settings and its hourly limit. The assistant reads every new message — they are checked every few seconds while the app runs — and answers as you, signed with its name. It never answers its own messages.</div>
          {c.chats.map((chat) => (
            <div key={chat.id} className="flex items-center gap-3 rounded-xl border bg-muted/50 px-3 py-2">
              <span className="min-w-0 flex-1 truncate text-[14px] font-medium">{chat.name ?? "Chat"}</span>
              <Button variant="ghost" size="sm" onClick={() => setShownChat(shownChat === chat.id ? undefined : chat.id)}>{shownChat === chat.id ? "Hide the messages" : "Latest messages"}</Button>
              <Button variant="outline" size="sm" onClick={() => { if (shownChat === chat.id) setShownChat(undefined); void save({ chats: c.chats.filter((x) => x.id !== chat.id) }); }}>Remove</Button>
            </div>
          ))}
          {shownChat && c.chats.some((x) => x.id === shownChat) && <Messages chatId={shownChat} messengerId={s.id} />}
          <form className="flex flex-col gap-2" onSubmit={(e) => { e.preventDefault(); void choose(); }}>
            <div className="flex gap-2">
              <input className="input flex-1" placeholder="Link of the chat (in Teams: right-click the chat › Copy link)" value={link} onChange={(e) => setLink(e.target.value)} />
              <Button type="submit" disabled={!link.trim() || checking}>{checking ? <Loader2Icon className="animate-spin" /> : null} {c.chats.length ? "Add this chat" : "Use this chat"}</Button>
            </div>
            {linkError && <ErrorBox>{linkError}</ErrorBox>}
          </form>
          {s.status?.startsWith("error") && <ErrorBox>{s.status}</ErrorBox>}
        </Card>
        <Card title="The assistant" aside={<BotIcon className="size-4 text-muted-foreground" />}>
          <label className="label">Name (its signature, and how people call it)</label>
          <input className="input" defaultValue={c.name} onBlur={(e) => e.target.value.trim() && e.target.value !== c.name && void save({ name: e.target.value.trim() })} />
          <div className="flex flex-wrap items-center gap-4">
            <label className="flex items-center gap-2 text-[13px]">
              Answers
              <select className="input w-64" value={c.mode} onChange={(e) => void save({ mode: e.target.value as Config["mode"] })}>
                <option value="all">every message</option>
                <option value="mentions">only when its name is written</option>
                {c.mode === "relevant" && <option value="relevant">whatever concerns it (legacy)</option>}
              </select>
            </label>
            <label className="flex items-center gap-2 text-[13px]">From
              <select className="input w-64" value={c.audience} onChange={(e) => void save({ audience: e.target.value as Config["audience"] })}>
                <option value="all">everyone</option><option value="self">only the signed-in user</option>
              </select>
            </label>
            <label className="flex items-center gap-2 text-[13px]">
              Looks for new messages every
              <input type="number" min={2} className="input w-20" defaultValue={c.checkSeconds ?? 8} onBlur={(e) => void save({ checkSeconds: Math.max(2, Number(e.target.value) || 8) })} />
              seconds
            </label>
            <label className="flex items-center gap-2 text-[13px]">
              At most
              <input type="number" className="input w-20" defaultValue={c.maxPerHour} onBlur={(e) => void save({ maxPerHour: Math.max(1, Number(e.target.value) || 20) })} />
              answers an hour
            </label>
          </div>
          <Button variant="outline" size="sm" className="self-start" onClick={() => void reset()}><RotateCcwIcon /> Reset the limit</Button>
        </Card>
        </>}
        {tab === "configuration" && <>
        <Card title="Instructions">
          <label className="label">Description</label>
          <textarea className="input h-auto min-h-20 py-2" defaultValue={c.description} onBlur={(e) => e.target.value !== c.description && void save({ description: e.target.value })} />
          <label className="label">General instructions</label>
          <textarea className="input h-auto min-h-24 py-2" defaultValue={c.instructions} onBlur={(e) => e.target.value !== c.instructions && void save({ instructions: e.target.value })} />
        </Card>
        <Card title="Capabilities">
          {([["dax", "DAX"], ["gif", "GIF"], ["excel", "Excel"], ["powerpoint", "PowerPoint"], ["powerbi", "Power BI"]] as const).map(([key, label]) => <label key={key} className="flex items-center gap-3 text-[13px]"><Switch checked={c.capabilities[key]} onCheckedChange={(v) => capability(key, v)} />{label}</label>)}
        </Card>
        <Card title="What it knows" aside={<SparklesIcon className="size-4 text-muted-foreground" />}>
          {projectError && <ErrorBox>{projectError}</ErrorBox>}
          {reportsError && <ErrorBox>{reportsError}</ErrorBox>}
          {modelsError && <ErrorBox>{modelsError}</ErrorBox>}
          <div className="label">Documents (given whole to it: SharePoint and Confluence documents of the library)</div>
          <Checks items={(resources ?? []).map((r) => ({ id: r.id, name: r.name }))} ids={c.resourceIds} onChange={(resourceIds) => void save({ resourceIds })} empty="No document in the library." />
          <div className="label">Reports</div>
          <Checks items={(reports ?? []).map((e) => ({ id: e.id, name: e.name }))} ids={c.reportIds} onChange={(reportIds) => void save({ reportIds })} empty="No report in the library." />
          <div className="label">Semantic models (it queries them for the figures)</div>
          <Checks items={(models ?? []).map((e) => ({ id: e.id, name: e.name }))} ids={c.datasetIds} onChange={(datasetIds) => void save({ datasetIds })} empty="No model in the library." />
        </Card>
        </>}
      </div>
    </Workspace>
  );
}
