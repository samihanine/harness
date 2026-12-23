/**
 * A presentation: its slides (`-presenter.md`, markdown between `---` lines) typed or drawn, its layouts (its own, in
 * the `-layout` folder next to it, and the Library's), full screen with the Power BI views live, PowerPoint and PDF.
 */
import { useEffect, useMemo, useState } from "react";
import { PlayIcon, PlusIcon, RotateCwIcon, StarIcon } from "lucide-react";
import { baseName, layoutFolder, fileName } from "@shared/files";
import { exampleFor, parseSlides, slideContent, type Template } from "@shared/slides";
import { ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { FullScreen, Preview } from "@/features/presenter/present";
import { refreshPowerbi, SlideView, useTemplates, type Layout } from "@/features/presenter/slides";
import { errorText, get } from "@/lib/api";
import { db } from "@/lib/db";
import { at } from "@/lib/projects";
import { cn } from "@/lib/utils";
import { ExportButton, FileBar, tell, Views, type ViewerProps } from "./common";
import { TextEditor, useText } from "./text";

type Deck = { title: string; markdown: string; templates: Template[]; own: string[]; count: number; errors: string[] };

/** The drawn deck, read again when its text or its layouts change. */
function useDeck(project: number, path: string, version?: string) {
  const [deck, setDeck] = useState<Deck>();
  const [error, setError] = useState<string>();
  useEffect(() => {
    let gone = false;
    get<Deck>(at(project, "deck", path)).then((d) => !gone && (setDeck(d), setError(undefined)), (e) => !gone && setError(errorText(e)));
    return () => void (gone = true);
  }, [project, path, version]);
  return { deck, error };
}

function LayoutCard({ t, row, onUse }: { t: Template; row?: Layout; onUse?: () => void }) {
  return (
    <div className="flex flex-col overflow-hidden rounded-2xl border bg-card">
      <SlideView template={t} content={parseSlides(exampleFor(t))[0] ?? slideContent("")} className="border-b" />
      <div className="flex flex-1 flex-col gap-1.5 p-3.5">
        <div className="flex items-center gap-2">
          {row && (
            <button title={row.favorite ? "Remove from favorites" : "Favorite: the assistant's first choice"} aria-label="Favorite" onClick={() => tell(db.update("layout", row.rowId, { favorite: row.favorite ? 0 : 1 }))}>
              <StarIcon className={cn("size-4", row.favorite ? "fill-primary text-primary" : "text-muted-foreground")} />
            </button>
          )}
          <span className="min-w-0 flex-1 truncate text-[13.5px] font-semibold">{t.name}</span>
          {onUse && <Button variant="outline" size="sm" onClick={onUse}><PlusIcon /> Slide</Button>}
        </div>
        {t.description && <div className="line-clamp-2 text-[12px] text-muted-foreground">{t.description}</div>}
      </div>
    </div>
  );
}

/** `layouts`: a version of the layouts' folder (its files' dates). */
export function PresenterViewer({ project, path, version, layouts }: ViewerProps & { layouts?: string }) {
  const file = useText(project, path, version);
  const { deck, error } = useDeck(project, path, `${version}|${layouts}`);
  const library = useTemplates();
  const [view, setView] = useState<"slides" | "content" | "layouts">("slides");
  const [playing, setPlaying] = useState<number>();
  const slides = useMemo(() => (deck ? parseSlides(deck.markdown) : []), [deck?.markdown]); // eslint-disable-line react-hooks/exhaustive-deps
  const templates = deck?.templates.length ? deck.templates : library;
  const own = (deck?.templates ?? []).filter((t) => deck!.own.includes(t.id));
  /** A slide of this look at the end of the text. */
  const add = (t: Template, key: string) => {
    const body = exampleFor(t).replace(/^template\s*:.*$/m, `template: ${key}`).trim();
    const text = file.text?.trim();
    file.change(`${text ? `${text}\n\n---\n` : ""}${body}\n`);
    setView("content");
  };
  return (
    <>
      <FileBar project={project} path={path} download={false} views={<Views value={view} onChange={setView} options={[{ id: "slides", label: "Slides" }, { id: "content", label: "Content" }, { id: "layouts", label: "Layouts" }]} />}>
        {slides.some((c) => c.powerbi.length || c.views?.length) && <Button variant="ghost" size="icon-sm" title="Take the Power BI pictures again (new data, a changed report)" aria-label="Refresh Power BI" onClick={refreshPowerbi}><RotateCwIcon /></Button>}
        <ExportButton project={project} path={path} format="pdf" label="PDF" name={baseName(path)} />
        <ExportButton project={project} path={path} format="pptx" label="PowerPoint" title="Power BI views stay live (Power BI's PowerPoint add-in)" name={baseName(path)} />
        <ExportButton project={project} path={path} format="pptx" views="pictures" label="PowerPoint, pictures" title="Power BI views as pictures: for people without Power BI" name={baseName(path)} />
        <Button variant="dark" size="sm" disabled={!slides.length} title="Full screen from the first slide (arrows, Esc)" onClick={() => setPlaying(0)}><PlayIcon /> Present</Button>
      </FileBar>
      {(error || (deck?.errors.length ?? 0) > 0) && <div className="p-3 pb-0"><ErrorBox>{error ?? deck!.errors.map((e, i) => <div key={i}>{e}</div>)}</ErrorBox></div>}
      {view === "content" ? (
        <TextEditor file={file} path={path} />
      ) : !deck ? (
        !error && <Loading />
      ) : view === "slides" ? (
        <div className="min-h-0 flex-1 overflow-auto">{slides.length ? <Preview slides={slides} templates={templates} onPresent={setPlaying} /> : <div className="p-8 text-center text-[13px] text-muted-foreground">No slide yet: ask the assistant, or write in Content.</div>}</div>
      ) : (
        <div className="flex min-h-0 flex-1 flex-col gap-6 overflow-auto p-5">
          {own.length > 0 && <LayoutGroup title={`This presentation (${fileName(layoutFolder(path))})`}>{own.map((t) => <LayoutCard key={t.id} t={t} onUse={() => add(t, t.id)} />)}</LayoutGroup>}
          <LayoutGroup title="Library">{library.map((t) => <LayoutCard key={t.rowId} t={t} row={t} onUse={() => add(t, t.key || t.id)} />)}</LayoutGroup>
        </div>
      )}
      {playing !== undefined && slides.length > 0 && <FullScreen slides={slides} templates={templates} start={Math.min(playing, slides.length - 1)} onClose={() => setPlaying(undefined)} />}
    </>
  );
}

function LayoutGroup({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <section className="flex flex-col gap-3">
      <div className="text-[13.5px] font-semibold">{title}</div>
      <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fill, minmax(260px, 1fr))" }}>{children}</div>
    </section>
  );
}

/** A layouts folder opened by itself: each layout drawn with its example. */
export function LayoutsViewer({ project, path, version }: ViewerProps) {
  const { deck, error } = useDeck(project, path.replace(/-layout$/i, "-presenter.md"), version);
  const own = (deck?.templates ?? []).filter((t) => deck!.own.includes(t.id));
  if (error) return <div className="p-5"><ErrorBox>{error}</ErrorBox></div>;
  if (!deck) return <Loading />;
  return <div className="min-h-0 flex-1 overflow-auto p-5">{own.length ? <LayoutGroup title={fileName(path)}>{own.map((t) => <LayoutCard key={t.id} t={t} />)}</LayoutGroup> : <div className="text-[13px] text-muted-foreground">No layout here yet.</div>}</div>;
}
