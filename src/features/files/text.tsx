/**
 * A text file read and changed by the user: saved as typed (each save a version), the assistant's or another program's
 * changes shown as they come — unless both happen at once, then the user chooses.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import CodeMirror from "@uiw/react-codemirror";
import { json as jsonLanguage } from "@codemirror/lang-json";
import { AlertTriangleIcon } from "lucide-react";
import { toast } from "sonner";
import { ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { ApiError, errorText, put } from "@/lib/api";
import { fileUrl, at, projectsChanged } from "@/lib/projects";
import { useTheme } from "@/lib/theme";

export function useText(project: number, path: string, version?: string) {
  const [text, setText] = useState<string>();
  const [error, setError] = useState<string>();
  const [conflict, setConflict] = useState(false);
  const modified = useRef(0);
  const typed = useRef<string>(undefined);
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const saving = useRef<Promise<void>>(Promise.resolve());

  const read = useCallback(async () => {
    const r = await fetch(fileUrl(project, path));
    if (!r.ok) throw new Error((await r.json().catch(() => undefined))?.error ?? `Error ${r.status}`);
    const body = await r.text();
    modified.current = Number(r.headers.get("X-Modified")) || 0;
    typed.current = undefined;
    setConflict(false);
    setError(undefined);
    setText(body);
  }, [project, path]);
  // Read again when the file changed elsewhere (what is being typed is not lost: its save then says so).
  useEffect(() => {
    if (typed.current !== undefined) return;
    if (version && modified.current && version.startsWith(`${modified.current}:`)) return;
    read().catch((e) => setError(errorText(e)));
  }, [read, version]);

  const save = useCallback(
    (force = false) => {
      clearTimeout(timer.current);
      saving.current = saving.current.then(async () => {
        const value = typed.current;
        if (value === undefined) return;
        try {
          const r = await put<{ modified: number }>(at(project, "file", path), { text: value, modified: force ? undefined : modified.current || undefined });
          modified.current = r.modified;
          if (typed.current === value) typed.current = undefined;
          setConflict(false);
          projectsChanged();
        } catch (e) {
          if (e instanceof ApiError && e.status === 409) setConflict(true);
          else toast.error(`Not saved: ${errorText(e)}`);
        }
      });
      return saving.current;
    },
    [project, path],
  );
  // Closing the tab keeps what was just typed.
  useEffect(() => () => void (typed.current !== undefined && save()), [save]);
  const change = useCallback(
    (v: string) => {
      setText(v);
      typed.current = v;
      clearTimeout(timer.current);
      timer.current = setTimeout(() => void save(), 1200);
    },
    [save],
  );
  return { text, error, change, conflict, reload: () => void read().catch((e) => setError(errorText(e))), overwrite: () => void save(true) };
}
export type TextFile = ReturnType<typeof useText>;

export function Conflict({ file }: { file: TextFile }) {
  if (!file.conflict) return null;
  return (
    <div className="flex items-center gap-2 border-b bg-warning/10 px-4 py-2 text-[12.5px]">
      <AlertTriangleIcon className="size-4 shrink-0 text-warning" />
      <span className="flex-1">This file changed while you were typing.</span>
      <Button size="sm" variant="outline" onClick={file.reload}>Take the new version</Button>
      <Button size="sm" variant="outline" onClick={file.overwrite}>Keep mine</Button>
    </div>
  );
}

export function TextEditor({ file, path, wrap = true }: { file: TextFile; path: string; wrap?: boolean }) {
  const { resolved } = useTheme();
  const extensions = useMemo(() => (/\.(json|jsonc|pbir|ipynb)$/i.test(path) ? [jsonLanguage()] : []), [path]);
  if (file.error) return <div className="p-5"><ErrorBox>{file.error}</ErrorBox></div>;
  if (file.text === undefined) return <Loading />;
  // Very long files: shown, not edited (the editor would freeze).
  if (file.text.length > 3_000_000) return <pre className="min-h-0 flex-1 overflow-auto p-4 font-mono text-[12px]">{file.text.slice(0, 400_000)}{"\n…"}</pre>;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <Conflict file={file} />
      <CodeMirror
        value={file.text}
        onChange={file.change}
        theme={resolved}
        extensions={extensions}
        basicSetup={{ foldGutter: true, highlightActiveLine: false }}
        className={`min-h-0 flex-1 overflow-hidden text-[13px] [&_.cm-editor]:h-full [&_.cm-editor]:!bg-transparent [&_.cm-gutters]:!border-0 [&_.cm-gutters]:!bg-transparent [&_.cm-scroller]:font-mono ${wrap ? "[&_.cm-line]:break-words [&_.cm-content]:!whitespace-pre-wrap [&_.cm-content]:!flex-shrink" : ""}`}
        height="100%"
      />
    </div>
  );
}
