/**
 * Presenter: the look apart from the content, both rows of the database. A presentation is its slides (a layout, a
 * markdown body, `key: value` fields) and their Power BI views (a report's page or visual, its own filters, in a slot
 * of the layout or at a place of the slide); layouts are the presentation's own or public. The same engine draws the
 * slides in Preview, in the AI's pictures, the PDF and the PowerPoint (editable). Content is the markdown alone;
 * Present: full screen with the Power BI views live. An existing PowerPoint or a picture is attached in the chat: the assistant redoes it.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { DownloadIcon, EyeIcon, FileTextIcon, LayoutTemplateIcon, PlayIcon, PlusIcon, PresentationIcon, RotateCwIcon, StarIcon } from "lucide-react";
import { toast } from "sonner";
import { exampleFor, parseSlides, slideContent } from "@shared/slides";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker, useElement } from "@/components/pickers";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { FullScreen, Preview } from "@/features/presenter/present";
import { refreshPowerbi, SlideView, useTemplates, type Layout } from "@/features/presenter/slides";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { errorText, get, put } from "@/lib/api";
import { db, dbChanged, useRows } from "@/lib/db";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/presenter")({ component: Presenter, validateSearch: screenSearch });

type TabId = "content" | "visual" | "preview";
type PresentationRow = { id: number; title: string; description: string | null };
type SlideRow = { id: number; presentation_id: number; position: number; layout_id: number | null; markdown: string; fields: string | null; hidden: number };
type Deck = { title: string; markdown: string; templates: Layout[]; slides: number[] };

/** A layout's example as a slide row: its `key: value` header lines (but the template's) and its body. */
function exampleRow(t: Layout) {
  const text = exampleFor(t);
  const at = text.search(/^---\s*$/m);
  const head = at >= 0 ? text.slice(0, at) : "";
  const body = at >= 0 ? text.slice(at).replace(/^---\s*\n?/, "") : text;
  const fields = head.split("\n").filter((l) => /^[A-Za-z][\w-]*\s*:/.test(l) && !/^template\s*:/.test(l)).join("\n");
  return { markdown: body.trim(), fields: fields || null };
}

const tell = (p: Promise<unknown>) => void p.catch((e) => toast.error(errorText(e)));

/** A presentation as the engine draws it (from its rows), read again when they change. */
function useDeck(id: number | undefined, slides: SlideRow[] | undefined) {
  const [deck, setDeck] = useState<Deck>();
  const [error, setError] = useState<string>();
  useEffect(() => {
    if (!id) return setDeck(undefined);
    get<Deck>(`/presentations/${id}/deck`).then((d) => (setDeck(d), setError(undefined)), (e) => setError(errorText(e)));
  }, [id, slides]);
  const contents = useMemo(() => (deck ? parseSlides(deck.markdown) : []), [deck?.markdown]); // eslint-disable-line react-hooks/exhaustive-deps
  return { deck, contents, error };
}

/** The slides' markdown as one text (a block per slide, between `---` lines), as the server reads it. */
const blocksOf = (text: string) => {
  const b = text.replace(/\r\n/g, "\n").split(/^---[ \t]*$/m).map((x) => x.trim());
  return b.length > 1 && !b.at(-1) ? b.slice(0, -1) : b;
};
const deckText = (slides: SlideRow[]) => slides.map((s) => s.markdown.trim()).join("\n\n---\n\n");

/**
 * The Content tab: the presentation's markdown, nothing else — a slide per block between `---` lines, saved as typed
 * (each block to its slide, whose layout and Power BI views stay; the Layouts tab adds a slide of a given look).
 */
function Content({ presentation, slides }: { presentation: PresentationRow; slides: SlideRow[] }) {
  const fromRows = deckText(slides);
  const [text, setText] = useState(fromRows);
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const typing = useRef(false);
  // The rows changed elsewhere (the assistant): shown, unless it is what is being typed.
  useEffect(() => void (!typing.current && blocksOf(text).join("\n---\n") !== blocksOf(fromRows).join("\n---\n") && setText(fromRows)), [fromRows]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => () => clearTimeout(timer.current), []);
  const change = (v: string) => {
    setText(v);
    typing.current = true;
    clearTimeout(timer.current);
    timer.current = setTimeout(() => tell(put(`/presentations/${presentation.id}/text`, { text: v }).then(dbChanged).finally(() => (typing.current = false))), 800);
  };
  return (
    <textarea
      value={text}
      onChange={(e) => change(e.target.value)}
      spellCheck={false}
      placeholder={"# Title\n\nA first point\n\n---\n\n# Next slide"}
      className="h-full w-full resize-none bg-transparent p-6 font-mono text-[13px] leading-relaxed outline-none"
    />
  );
}

/** A layout drawn with its example content, its favorite star and "Add a slide". */
function LayoutCard({ t, onUse }: { t: Layout; onUse: (t: Layout) => void }) {
  return (
    <div className="flex flex-col overflow-hidden rounded-2xl border bg-card">
      <SlideView template={t} content={parseSlides(exampleFor(t))[0] ?? slideContent("")} className="border-b" />
      <div className="flex flex-1 flex-col gap-2 p-4">
        <div className="flex items-center gap-2">
          <button title={t.favorite ? "Remove from favorites" : "Favorite: the assistant's first choice"} onClick={() => tell(db.update("layout", t.rowId, { favorite: t.favorite ? 0 : 1 }))}>
            <StarIcon className={cn("size-4", t.favorite ? "fill-primary text-primary" : "text-muted-foreground")} />
          </button>
          <span className="flex-1 text-[14px] font-semibold">{t.name}</span>
          <span className="rounded-full bg-muted px-2 py-0.5 font-mono text-[11px]">layout {t.rowId}</span>
        </div>
        <div className="text-[12.5px] text-muted-foreground">{t.description}</div>
        <div className="mt-auto flex flex-wrap gap-1.5 pt-1">
          <div className="flex-1" />
          <Button variant="outline" size="sm" onClick={() => onUse(t)}><PlusIcon /> Add a slide</Button>
        </div>
      </div>
    </div>
  );
}

/**
 * The Layouts tab: first the presentation's own layouts (made for it, or used by its slides), then the public ones
 * (built-in, the company's, other users' shared ones), favorites first; one is used for a new slide.
 */
function Visual({ presentation, slides, templates, onUse }: { presentation: PresentationRow; slides: SlideRow[]; templates: Layout[]; onUse: (t: Layout) => void }) {
  const used = new Set(slides.map((s) => s.layout_id));
  const own = templates.filter((t) => t.presentationId === presentation.id || used.has(t.rowId));
  const shared = templates.filter((t) => !own.includes(t) && t.public !== false);
  const others = templates.filter((t) => !own.includes(t) && !shared.includes(t));
  const group = (title: string, list: Layout[], note: string) =>
    list.length > 0 && (
      <section className="flex flex-col gap-3">
        <div>
          <div className="text-[14px] font-semibold">{title} <span className="font-normal text-muted-foreground">· {list.length}</span></div>
          <div className="text-[12.5px] text-muted-foreground">{note}</div>
        </div>
        <div className="grid gap-5 lg:grid-cols-2 2xl:grid-cols-3">{list.map((t) => <LayoutCard key={t.id} t={t} onUse={onUse} />)}</div>
      </section>
    );
  return (
    <div className="flex flex-col gap-6 p-6">
      {group("This presentation", own, "Made for this presentation, or used by its slides. Ask the assistant for a new layout or a change (also from an attached PowerPoint or picture).")}
      {!own.length && <div className="text-[12.5px] text-muted-foreground">No layout made for this presentation yet: ask the assistant for one (also from an attached PowerPoint or picture), or use a public one.</div>}
      {group("Public layouts", shared, "Shared by every presentation; ★ favorites are the assistant's first choice. Their rows are in the Library (layout, layout_element).")}
      {group("Your other layouts", others, "Made for your other presentations.")}
    </div>
  );
}

function Presenter() {
  const { rows: presentations, current, select } = useElement<PresentationRow>("presenter", "presentation");
  const [tab, setTab] = useState<TabId>("content");
  const [playing, setPlaying] = useState<number>();
  const templates = useTemplates();
  const { rows: slideRows } = useRows<SlideRow>(current ? "slide" : undefined, { presentation_id: current?.id }, { limit: 1000 });
  const slides = useMemo(() => [...(slideRows ?? [])].sort((a, b) => a.position - b.position || a.id - b.id), [slideRows]);
  const { deck, contents, error } = useDeck(current?.id, slideRows);
  const shown = useMemo(() => (deck ? contents.filter((_, n) => !slides.find((s) => s.id === deck.slides[n])?.hidden) : []), [deck, contents, slides]);
  const drawWith = deck?.templates.length ? deck.templates : templates;

  const create = () =>
    tell(db.insert("presentation", { title: "New presentation" }).then((r) => {
      if (r.id) (select(r.id), setTab("content"));
    }));
  const chat = useChat({
    screen: "presenter",
    item: current ? { kind: "presentation", id: current.id } : undefined,
    onEffect: (name, data) => {
      const it = data as { kind?: string; id?: number };
      if (name === "item" && it?.kind === "presentation" && it.id) select(it.id);
    },
  });
  return (
    <Workspace
      screen="presenter"
      title="Presenter"
      item={<RowPicker rows={presentations} current={current} onSelect={select} onCreate={create} createLabel="New presentation" onRename={(p, title) => tell(db.update("presentation", p.id, { title }))} onDelete={(p) => tell(db.remove("presentation", p.id))} empty="No presentation" library="presentation" />}
      actions={
        current && (
          <>
            {contents.some((c) => c.powerbi.length || c.views?.length) && <Button variant="ghost" size="sm" title="Take the Power BI pictures and places again (new data, a changed report); otherwise each page is loaded once for the session" onClick={refreshPowerbi}><RotateCwIcon /> Refresh Power BI</Button>}
            <Button variant="outline" size="sm" asChild><a href={`/api/presentations/${current.id}/pdf`} download><FileTextIcon /> PDF</a></Button>
            <Button variant="outline" size="sm" asChild><a href={`/api/presentations/${current.id}/pptx`} download><DownloadIcon /> PowerPoint</a></Button>
            <Button variant="dark" size="sm" disabled={!shown.length} title="Full screen from the first slide (arrows, Esc)" onClick={() => setPlaying(0)}><PlayIcon /> Present</Button>
          </>
        )
      }
      tabs={[
        { id: "content", label: "Content", icon: <PresentationIcon />, count: slides.length || undefined },
        { id: "visual", label: "Layouts", icon: <LayoutTemplateIcon />, count: templates.length || undefined },
        { id: "preview", label: "Preview", icon: <EyeIcon /> },
      ]}
      tab={tab}
      onTab={setTab}
      scroll={tab !== "content"}
      chat={<ChatPanel chat={chat} screen="presenter" itemLabel={(x) => presentations.find((d) => String(d.id) === x)?.title} accept="image/*,.pptx" placeholder={current ? "Describe the slides, or attach a PowerPoint or a picture to redo…" : "Describe the presentation to make…"} suggestions={["A 6-slide review of the pipeline with key figures and Power BI visuals", "Redo this PowerPoint with our layouts (attach it)", "Make a new layout: a big figure on the left, three points on the right"]} />}
    >
      {error && <div className="p-5 pb-0"><ErrorBox>{error}</ErrorBox></div>}
      {!current ? (
        <Empty icon={<PresentationIcon />} title="No presentation yet">
          Ask the assistant (it creates one), start empty — or attach an existing PowerPoint or a picture of a slide in the chat to redo it.
          <div><Button variant="dark" size="sm" className="mt-3" onClick={create}><PlusIcon /> New presentation</Button></div>
        </Empty>
      ) : tab === "content" ? (
        <Content key={current.id} presentation={current} slides={slides} />
      ) : tab === "visual" ? (
        <Visual presentation={current} slides={slides} templates={templates} onUse={(t) => tell(db.insert("slide", { presentation_id: current.id, position: (slides.at(-1)?.position ?? 0) + 1, layout_id: t.rowId, ...exampleRow(t) }).then(() => toast.success(`Slide "${t.name}" added at the end`)))} />
      ) : (
        <Preview slides={shown} templates={drawWith} onPresent={setPlaying} />
      )}
      {playing !== undefined && shown.length > 0 && <FullScreen slides={shown} templates={drawWith} start={Math.min(playing, shown.length - 1)} onClose={() => setPlaying(undefined)} />}
    </Workspace>
  );
}
