/** Where the message is written: text, files (dropped, pasted, chosen), `@` to name a file of the folder. */
import { useEffect, useImperativeHandle, useRef, useState, type Ref } from "react";
import { ArrowUpIcon, FileTextIcon, Loader2Icon, PlusIcon, SquareIcon, XIcon } from "lucide-react";
import { toast } from "sonner";
import { fileName, folderOf, kindOf, type TreeEntry } from "@shared/files";
import type { FileRef } from "@shared/types";
import { Button } from "@/components/ui/button";
import { KIND_ICONS } from "@/features/files/common";
import { errorText, fileUrl } from "@/lib/api";
import type { Chat } from "@/lib/chat";
import { keepFile } from "@/lib/store";
import { cn } from "@/lib/utils";

export type ComposerHandle = { insert: (text: string) => void; add: (files: Iterable<File>) => void };
/** The message being written in each conversation: kept while another one is looked at. */
const drafts = new Map<string, { text: string; files: FileRef[] }>();

export function Composer({ chat, entries, placeholder, handle }: { chat: Chat; entries: TreeEntry[]; placeholder?: string; handle?: Ref<ComposerHandle> }) {
  const [text, setText] = useState(drafts.get(chat.id)?.text ?? "");
  const [files, setFiles] = useState<FileRef[]>(drafts.get(chat.id)?.files ?? []);
  const [uploading, setUploading] = useState(0);
  const [mention, setMention] = useState<{ from: number; query: string; at: number }>();
  const input = useRef<HTMLInputElement>(null);
  const area = useRef<HTMLTextAreaElement>(null);
  useEffect(() => {
    drafts.set(chat.id, { text, files });
    const el = area.current;
    if (el) (el.style.height = "auto"), (el.style.height = `${Math.min(240, el.scrollHeight)}px`);
  }, [chat.id, text, files]);
  const add = async (list: Iterable<File>) => {
    for (const f of list) {
      setUploading((n) => n + 1);
      try {
        if (f.size > 100 * 1024 * 1024) throw new Error(`${f.name} is larger than 100 MB: put it in the project's folder instead`);
        const ref = await keepFile(f, f.name || "picture.png");
        setFiles((x) => [...x, ref]);
      } catch (e) {
        toast.error(errorText(e));
      } finally {
        setUploading((n) => n - 1);
      }
    }
  };
  useImperativeHandle(handle, () => ({
    insert: (t) => (setText((x) => `${x}${x && !/\s$/.test(x) ? " " : ""}${t} `), area.current?.focus()),
    add: (f) => void add(f),
  }), []); // eslint-disable-line react-hooks/exhaustive-deps

  // "@bud": the files whose path holds it.
  const matches = mention ? entries.filter((e) => kindOf(e.path, e.dir) !== "folder" && e.path.toLowerCase().includes(mention.query.toLowerCase())).slice(0, 8) : [];
  const look = (el: HTMLTextAreaElement) => {
    const before = el.value.slice(0, el.selectionStart);
    const m = before.match(/(?:^|\s)@([^\s@]*)$/);
    setMention(m ? { from: before.length - m[1].length - 1, query: m[1], at: 0 } : undefined);
  };
  const choose = (path: string) => {
    const m = mention!;
    const end = m.from + 1 + m.query.length;
    const named = /\s/.test(path) ? `"${path}"` : path;
    setText(`${text.slice(0, m.from)}${named} ${text.slice(end)}`);
    setMention(undefined);
    requestAnimationFrame(() => area.current?.setSelectionRange(m.from + named.length + 1, m.from + named.length + 1));
  };
  const ready = (text.trim() || files.length) && !uploading;
  const send = () => {
    if (chat.running || !ready) return;
    // Forgotten first: the first message moves the composer to the bottom (another one is drawn).
    drafts.delete(chat.id);
    void chat.send(text.trim(), files);
    setText("");
    setFiles([]);
  };
  return (
    <div className="relative">
      {matches.length > 0 && (
        <div role="listbox" className="absolute bottom-full left-0 z-30 mb-2 w-full max-w-md overflow-hidden rounded-2xl border bg-popover p-1 shadow-lg">
          {matches.map((e, i) => (
            <button key={e.path} role="option" aria-selected={i === mention!.at} onMouseDown={(ev) => (ev.preventDefault(), choose(e.path))} className={cn("flex w-full items-center gap-2 rounded-xl px-2.5 py-1.5 text-left text-[13px] [&_svg]:size-4 [&_svg]:shrink-0", i === mention!.at && "bg-muted")}>
              {KIND_ICONS[kindOf(e.path, e.dir)]} <span className="truncate">{fileName(e.path)}</span> <span className="min-w-0 truncate text-[12px] text-muted-foreground">{folderOf(e.path)}</span>
            </button>
          ))}
        </div>
      )}
      <div className="rounded-[28px] border bg-card px-3 py-2.5 shadow-[0_2px_12px_rgba(0,0,0,0.05)] focus-within:border-foreground/25">
        {(files.length > 0 || uploading > 0) && (
          <div className="mb-2 flex flex-wrap gap-1.5 px-1">
            {files.map((f) => (
              <span key={f.id} className="flex items-center gap-1.5 rounded-xl border bg-muted/50 py-1 pr-1.5 pl-1.5 text-[12.5px]">
                {f.type.startsWith("image/") ? <img src={fileUrl(f.id)} alt="" className="size-7 rounded-lg object-cover" /> : <FileTextIcon className="size-4 text-muted-foreground" />}
                <span className="max-w-40 truncate">{f.name}</span>
                <button onClick={() => setFiles((x) => x.filter((y) => y.id !== f.id))} aria-label={`Remove ${f.name}`}><XIcon className="size-3.5" /></button>
              </span>
            ))}
            {uploading > 0 && <Loader2Icon className="m-1.5 size-4 animate-spin" />}
          </div>
        )}
        <textarea
          ref={area}
          value={text}
          rows={1}
          autoFocus
          aria-label="Message"
          onChange={(e) => (setText(e.target.value), look(e.target))}
          onBlur={() => setMention(undefined)}
          onPaste={(e) => {
            const pasted = [...e.clipboardData.files];
            if (pasted.length) (e.preventDefault(), void add(pasted));
          }}
          onKeyDown={(e) => {
            if (matches.length && mention) {
              if (e.key === "ArrowDown" || e.key === "ArrowUp") return e.preventDefault(), setMention({ ...mention, at: (mention.at + (e.key === "ArrowDown" ? 1 : matches.length - 1)) % matches.length });
              if (e.key === "Enter" || e.key === "Tab") return e.preventDefault(), choose(matches[mention.at].path);
              if (e.key === "Escape") return e.preventDefault(), setMention(undefined);
            }
            if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) (e.preventDefault(), send());
          }}
          placeholder={placeholder ?? "Ask anything"}
          className="max-h-60 w-full resize-none bg-transparent px-2 py-1 text-[15px] outline-none placeholder:text-muted-foreground/80"
        />
        <div className="mt-1 flex items-center gap-1">
          <input ref={input} type="file" multiple hidden onChange={(e) => (e.target.files && void add([...e.target.files]), (e.target.value = ""))} />
          <Button variant="ghost" size="icon-sm" className="rounded-full" onClick={() => input.current?.click()} title="Attach files" aria-label="Attach files"><PlusIcon className="size-5" /></Button>
          <div className="flex-1" />
          {chat.running ? (
            <Button variant="dark" size="icon-sm" className="rounded-full" onClick={chat.stop} aria-label="Stop"><SquareIcon className="size-3 fill-current" /></Button>
          ) : (
            <Button variant="dark" size="icon-sm" className="rounded-full" onClick={send} disabled={!ready} aria-label="Send"><ArrowUpIcon /></Button>
          )}
        </div>
      </div>
    </div>
  );
}
