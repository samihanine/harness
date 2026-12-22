/**
 * The messages of a conversation, as wide as a page: the user's in a bubble, the assistant's as text with the steps it
 * took (folded into one line once it has answered), its questions with buttons, the files it changed (a click opens
 * them) and the go-ahead it asks before a script or a deletion.
 */
import { useState } from "react";
import { CheckIcon, ChevronRightIcon, CircleAlertIcon, CopyIcon, FileTextIcon, Loader2Icon, ShieldQuestionIcon, TerminalIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import { fileName, kindOf } from "@shared/files";
import type { Approval, ChatItem } from "@shared/types";
import { Markdown } from "@/components/markdown";
import { Button } from "@/components/ui/button";
import { KIND_ICONS } from "@/features/files/common";
import { errorText, fileUrl as uploadUrl } from "@/lib/api";
import { stepLabel, type Chat } from "@/lib/chat";
import { fileUrl } from "@/lib/projects";
import { saveSettings } from "@/lib/settings";
import { cn } from "@/lib/utils";

type Assistant = Extract<ChatItem, { kind: "assistant" }>;
type User = Extract<ChatItem, { kind: "user" }>;

/** A file of the conversation's folder, as a chip that opens its tab. */
export function FileChip({ path, dir, onOpen }: { path: string; dir?: boolean; onOpen: (path: string) => void }) {
  return (
    <button onClick={() => onOpen(path)} title={path} className="flex max-w-72 items-center gap-1.5 rounded-xl border bg-card px-2.5 py-1.5 text-[12.5px] hover:bg-muted [&_svg]:size-4 [&_svg]:shrink-0">
      {KIND_ICONS[kindOf(path, dir)]}
      <span className="truncate">{fileName(path)}</span>
    </button>
  );
}

function UserMessage({ item, project, onOpen }: { item: User; project?: number; onOpen: (path: string) => void }) {
  return (
    <div className="flex flex-col items-end gap-1.5">
      {item.files?.length ? (
        <div className="flex flex-wrap justify-end gap-1.5">
          {item.files.map((f) =>
            f.type.startsWith("image/") ? (
              <button key={f.id} onClick={() => f.path && onOpen(f.path)} title={f.name}><img src={f.path && project ? fileUrl(project, f.path) : uploadUrl(f.id)} alt={f.name} className="max-h-48 rounded-2xl border" /></button>
            ) : f.path ? (
              <FileChip key={f.id} path={f.path} onOpen={onOpen} />
            ) : (
              <span key={f.id} className="flex items-center gap-1.5 rounded-xl border bg-card px-2.5 py-1.5 text-[12.5px]"><FileTextIcon className="size-4 text-muted-foreground" /> {f.name}</span>
            ),
          )}
        </div>
      ) : null}
      {item.text && <div className="max-w-[80%] rounded-3xl bg-muted px-4.5 py-2.5 text-[14.5px] break-words whitespace-pre-wrap">{item.text}</div>}
    </div>
  );
}

const seconds = (ms: number) => (ms < 60_000 ? `${(ms / 1000).toFixed(1)} s` : `${Math.floor(ms / 60_000)} min ${Math.round((ms % 60_000) / 1000)} s`);

function Steps({ tools, running }: { tools: Assistant["tools"]; running?: boolean }) {
  const [open, setOpen] = useState<boolean>();
  const [detail, setDetail] = useState<string>();
  const steps = tools.filter((t) => t.name !== "ask_user");
  if (!steps.length) return null;
  const failed = steps.filter((t) => t.status === "error").length;
  const spent = steps.reduce((a, t) => a + (t.ms ?? 0), 0);
  // While it works: the last steps, as they come. Then one line.
  const shown = open ? steps : running ? steps.slice(-3) : [];
  return (
    <div className="flex flex-col gap-0.5 text-[13px] text-muted-foreground">
      {(!running || steps.length > 3) && (
        <button onClick={() => setOpen(!open)} className="flex items-center gap-1.5 self-start rounded-lg py-0.5 pr-2 hover:text-foreground">
          <ChevronRightIcon className={cn("size-3.5 transition-transform", open && "rotate-90")} />
          {steps.length} step{steps.length > 1 ? "s" : ""}
          {spent ? ` · ${seconds(spent)}` : ""}
          {failed && !running ? ` · ${failed} tried again` : ""}
        </button>
      )}
      {shown.map((t) => {
        const { did, on } = stepLabel(t.name, t.args);
        return (
          <div key={t.id} className="min-w-0">
            <button onClick={() => setDetail(detail === t.id ? undefined : t.id)} className="flex w-full min-w-0 items-center gap-2 rounded-lg px-1 py-0.5 text-left hover:bg-muted">
              {t.status === "running" ? <Loader2Icon className="size-3.5 shrink-0 animate-spin" /> : t.status === "error" ? <CircleAlertIcon className="size-3.5 shrink-0 text-warning" /> : <CheckIcon className="size-3.5 shrink-0 text-success" />}
              <span className="shrink-0">{did}</span>
              {on && <span className="min-w-0 flex-1 truncate text-muted-foreground/70">{on}</span>}
            </button>
            {detail === t.id && (
              <div className="my-1 ml-5 flex flex-col gap-1.5 rounded-xl bg-muted/60 p-2.5 font-mono text-[11.5px]">
                <pre className="max-h-60 overflow-auto break-words whitespace-pre-wrap">{typeof t.args === "string" ? t.args : JSON.stringify(t.args, null, 1)}</pre>
                {t.result && <pre className={cn("max-h-60 overflow-auto border-t pt-1.5 break-words whitespace-pre-wrap", t.status === "error" && "text-destructive")}>{t.result}</pre>}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

function Ask({ ask, active, onAnswer }: { ask: NonNullable<Assistant["ask"]>; active: boolean; onAnswer: (t: string) => void }) {
  const [picked, setPicked] = useState<Record<number, string[]>>({});
  const complete = ask.questions.every((_, i) => picked[i]?.length);
  const answer = (p = picked) => onAnswer(ask.questions.map((q, i) => (ask.questions.length > 1 ? `${q.question} → ${(p[i] ?? []).join(", ")}` : (p[i] ?? []).join(", "))).join("\n"));
  return (
    <div className="flex flex-col gap-3.5 rounded-2xl border p-4">
      {ask.message && <Markdown>{ask.message}</Markdown>}
      {ask.questions.map((q, i) => (
        <div key={i} className="flex flex-col gap-2">
          <div className="text-[14px] font-semibold">{q.question}</div>
          <div className="flex flex-wrap gap-1.5">
            {q.options.map((o) => {
              const on = picked[i]?.includes(o);
              return (
                <button
                  key={o}
                  disabled={!active}
                  onClick={() => {
                    const next = { ...picked, [i]: q.multiple ? (on ? picked[i].filter((x) => x !== o) : [...(picked[i] ?? []), o]) : [o] };
                    setPicked(next);
                    // One single-choice question: answered at once.
                    if (ask.questions.length === 1 && !q.multiple) answer(next);
                  }}
                  className={cn("rounded-full border px-3.5 py-1.5 text-left text-[13.5px] transition-colors disabled:opacity-60", on ? "border-foreground bg-foreground text-background" : "bg-card hover:bg-muted")}
                >
                  {o}
                </button>
              );
            })}
          </div>
        </div>
      ))}
      {active && (ask.questions.length > 1 || ask.questions.some((q) => q.multiple)) && <Button variant="dark" size="sm" className="self-start" disabled={!complete} onClick={() => answer()}>Send answers</Button>}
    </div>
  );
}

/** What the assistant wants to do, before it does it. */
export function ApprovalCard({ approval: a, onAnswer }: { approval: Approval; onAnswer: (ok: boolean) => void }) {
  const always = async () => {
    try {
      await saveSettings({ ai: { scripts: "allow" } });
      onAnswer(true);
    } catch (e) {
      toast.error(errorText(e));
    }
  };
  return (
    <div role="alertdialog" aria-label={a.title} className="flex min-w-0 flex-col gap-3 rounded-2xl border border-primary/50 bg-card p-4 shadow-[0_4px_20px_rgba(0,0,0,0.05)]">
      <div className="flex items-center gap-2 text-[14px] font-semibold">
        {a.kind === "script" ? <TerminalIcon className="size-4.5 shrink-0" /> : a.kind === "delete" ? <Trash2Icon className="size-4.5 shrink-0 text-destructive" /> : <ShieldQuestionIcon className="size-4.5 shrink-0" />}
        <span className="min-w-0 break-words">{a.title}</span>
        {a.language && <span className="ml-auto text-[11.5px] font-normal text-muted-foreground">{a.language}</span>}
      </div>
      {a.detail && <pre className="max-h-72 overflow-auto rounded-xl bg-muted/70 p-3 font-mono text-[12px] whitespace-pre-wrap">{a.detail}</pre>}
      <div className="flex flex-wrap items-center gap-2">
        <Button variant={a.kind === "delete" ? "destructive" : "dark"} size="sm" onClick={() => onAnswer(true)}>{a.kind === "delete" ? "Delete" : "Allow"}</Button>
        <Button variant="outline" size="sm" onClick={() => onAnswer(false)}>Refuse</Button>
        {a.kind === "script" && <button onClick={() => void always()} className="ml-auto text-[12.5px] text-muted-foreground hover:text-foreground" title="Changed back in Settings › AI">Always allow scripts</button>}
      </div>
    </div>
  );
}

function AssistantMessage({ item, last, status, waiting, onAnswer, onOpen }: { item: Assistant; last: boolean; status?: string; waiting: boolean; onAnswer: (t: string) => void; onOpen: (path: string) => void }) {
  const [copied, setCopied] = useState(false);
  const copy = () => void navigator.clipboard.writeText(item.text).then(() => (setCopied(true), setTimeout(() => setCopied(false), 1500)));
  return (
    <div className="group/msg flex min-w-0 flex-col gap-2.5">
      <Steps tools={item.tools} running={item.running} />
      {/* A question is shown alone: its card says everything (the text written beside it is not shown). */}
      {item.text && !item.ask && <div className="min-w-0 text-[14.5px] leading-relaxed"><Markdown>{item.text}</Markdown></div>}
      {item.ask && <Ask ask={item.ask} active={last && !item.running} onAnswer={onAnswer} />}
      {!item.running && item.changed?.length ? (
        <div className="flex flex-wrap gap-1.5">
          {item.changed.slice(0, 8).map((p) => <FileChip key={p} path={p} onOpen={onOpen} />)}
          {item.changed.length > 8 && <span className="self-center text-[12.5px] text-muted-foreground">+{item.changed.length - 8} files</span>}
        </div>
      ) : null}
      {item.error && <div className="flex items-start gap-2 rounded-xl border border-destructive/30 bg-destructive/5 px-3 py-2 text-[13px] text-destructive"><CircleAlertIcon className="mt-0.5 size-3.5 shrink-0" /> <span className="min-w-0 break-words">{item.error}</span></div>}
      {item.running && status && !waiting && <div className="animate-pulse text-[13.5px] text-muted-foreground">{status}</div>}
      {!item.running && item.text && !item.ask && (
        <button onClick={copy} title="Copy" aria-label="Copy the answer" className={cn("-ml-1.5 self-start rounded-lg p-1.5 text-muted-foreground hover:bg-muted hover:text-foreground", !last && "opacity-0 group-hover/msg:opacity-100 focus-visible:opacity-100")}>{copied ? <CheckIcon className="size-4" /> : <CopyIcon className="size-4" />}</button>
      )}
    </div>
  );
}

export function Messages({ chat, onOpen }: { chat: Chat; onOpen: (path: string) => void }) {
  const last = chat.items.length - 1;
  return (
    <div className="flex flex-col gap-7">
      {chat.items.map((it, i) =>
        it.kind === "user" ? (
          <UserMessage key={i} item={it} project={chat.conversation?.project_id ?? undefined} onOpen={onOpen} />
        ) : (
          <AssistantMessage key={i} item={it} last={i === last} status={i === last ? chat.status : undefined} waiting={!!chat.approval} onAnswer={(t) => void chat.send(t)} onOpen={onOpen} />
        ),
      )}
      {chat.approval && <ApprovalCard approval={chat.approval} onAnswer={(ok) => void chat.answerApproval(ok)} />}
    </div>
  );
}
