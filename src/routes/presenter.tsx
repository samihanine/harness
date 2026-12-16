/**
 * Presenter: the look apart from the content, both rows of the database. A presentation is its slides (a layout, a
 * markdown body, `key: value` fields) and their Power BI views (a report's page or visual, its own filters, in a slot
 * of the layout or at a place of the slide); layouts are shared (the company's, everyone's public ones). The same
 * engine draws the slides here, in the AI's pictures, the PDF and the PowerPoint (editable). Present: full screen with
 * the Power BI views live. An existing PowerPoint or a picture is attached in the chat: the assistant redoes it.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { ArrowDownIcon, ArrowUpIcon, CopyIcon, DownloadIcon, EyeOffIcon, FileTextIcon, LayoutTemplateIcon, Loader2Icon, PlayIcon, PlusIcon, PresentationIcon, RotateCwIcon, StarIcon, Trash2Icon } from "lucide-react";
import { toast } from "sonner";
import { exampleFor, parseSlides, slideContent, templateOf, templateSlots, type SlideContent } from "@shared/slides";
import { Workspace } from "@/components/workspace";
import { ChatPanel } from "@/components/chat-panel";
import { RowPicker, useElement } from "@/components/pickers";
import { DataGrid } from "@/components/data-grid";
import { Empty, ErrorBox } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Present } from "@/features/presenter/present";
import { refreshPowerbi, SlideView, useTemplates, type Layout } from "@/features/presenter/slides";
import { useChat } from "@/lib/chat";
import { screenSearch } from "@/lib/params";
import { errorText, get } from "@/lib/api";
import { db, useRows } from "@/lib/db";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/presenter")({ component: Presenter, validateSearch: screenSearch });

type TabId = "content" | "visual" | "present";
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

/** A text of a slide row, kept as typed and written once the typing stops. */
function SlideText({ slide, column, rows, placeholder }: { slide: SlideRow; column: "markdown" | "fields"; rows: number; placeholder?: string }) {
  const [text, setText] = useState(slide[column] ?? "");
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const typing = useRef(false);
  useEffect(() => void (!typing.current && setText(slide[column] ?? "")), [slide[column]]); // eslint-disable-line react-hooks/exhaustive-deps
  const change = (v: string) => {
    setText(v);
    typing.current = true;
    clearTimeout(timer.current);
    timer.current = setTimeout(() => tell(db.update("slide", slide.id, { [column]: v }).finally(() => (typing.current = false))), 700);
  };
  return <textarea value={text} onChange={(e) => change(e.target.value)} rows={rows} placeholder={placeholder} spellCheck={false} className="rounded-2xl border bg-muted/30 p-4 font-mono text-[12.5px] leading-relaxed outline-none focus:border-foreground/30" />;
}

/** The Content tab: the slides on the left, the chosen one drawn large, its layout, text, fields and Power BI views. */
function Content({ presentation, slides, deck, contents, templates }: { presentation: PresentationRow; slides: SlideRow[]; deck?: Deck; contents: SlideContent[]; templates: Layout[] }) {
  const [index, setIndex] = useState(0);
  const i = Math.min(index, Math.max(0, slides.length - 1));
  const s = slides[i];
  const at = deck && s ? deck.slides.indexOf(s.id) : -1;
  const c = at >= 0 ? contents[at] : undefined;
  const all = deck?.templates.length ? deck.templates : templates;
  const contentLayout = (templates.find((t) => t.key === "content") ?? templates[0])?.rowId;
  const add = (after = slides.length - 1, from?: SlideRow) =>
    tell((async () => {
      // The slides after it move down one place.
      for (const x of slides.slice(after + 1).reverse()) await db.update("slide", x.id, { position: x.position + 1 });
      await db.insert("slide", { presentation_id: presentation.id, position: (slides[after]?.position ?? 0) + 1, layout_id: from?.layout_id ?? contentLayout ?? null, markdown: from?.markdown ?? "# New slide\n\n- A first point", fields: from?.fields ?? null });
      setIndex(after + 1);
    })());
  const swap = (a: number, b: number) =>
    tell((async () => {
      const pa = slides[a].position;
      const pb = slides[b].position === pa ? pa + (b > a ? 1 : -1) : slides[b].position;
      await db.update("slide", slides[a].id, { position: pb });
      await db.update("slide", slides[b].id, { position: pa });
      setIndex(b);
    })());
  return (
    <div className="flex h-full flex-col gap-3 p-5">
      <div className="flex flex-wrap items-center gap-2">
        <div className="flex-1 text-[12.5px] text-muted-foreground">{slides.length} slide{slides.length === 1 ? "" : "s"} · changes are saved as you type; the assistant works on the same rows.</div>
        <Button variant="outline" size="sm" onClick={() => add(i)}><PlusIcon /> Slide</Button>
      </div>
      {!s ? (
        <Empty icon={<PresentationIcon />} title="No slide yet">Ask the assistant, or add a slide.</Empty>
      ) : (
        <div className="flex min-h-0 flex-1 gap-4">
          <div className="flex w-48 shrink-0 flex-col gap-2 overflow-y-auto pr-1">
            {slides.map((x, n) => {
              const k = deck ? deck.slides.indexOf(x.id) : -1;
              const cx = k >= 0 ? contents[k] : undefined;
              return (
                <button key={x.id} onClick={() => setIndex(n)} className={cn("rounded-xl border-2 p-1 text-left", n === i ? "border-primary" : "border-transparent hover:border-border", x.hidden && "opacity-50")}>
                  {cx ? <SlideView template={templateOf(all, cx.template)} content={cx} className="rounded-lg border" /> : <div className="aspect-video rounded-lg border bg-muted/40" />}
                  <div className="mt-1 flex items-center gap-1 truncate px-1 text-[11.5px] text-muted-foreground">{x.hidden ? <EyeOffIcon className="size-3" /> : null}{n + 1} · {cx?.title ?? `slide ${x.id}`}</div>
                </button>
              );
            })}
          </div>
          <div className="flex min-w-0 flex-1 flex-col gap-3 overflow-y-auto pr-1">
            {c ? <SlideView template={templateOf(all, c.template)} content={c} className="rounded-2xl border shadow-sm" /> : <div className="flex aspect-video items-center justify-center rounded-2xl border text-muted-foreground"><Loader2Icon className="size-4 animate-spin" /></div>}
            <div className="flex flex-wrap items-center gap-1">
              <span className="text-[12.5px] text-muted-foreground">Slide {s.id} · layout</span>
              <select value={s.layout_id ?? ""} onChange={(e) => tell(db.update("slide", s.id, { layout_id: e.target.value ? Number(e.target.value) : null }))} className="input h-8 w-56 py-0 text-[12.5px]">
                {templates.map((t) => <option key={t.rowId} value={t.rowId}>{t.favorite ? "★ " : ""}{t.name}</option>)}
              </select>
              <span className="min-w-0 flex-1 truncate text-[12px] text-muted-foreground">{c ? `slots: ${templateSlots(templateOf(all, c.template)).join(", ")}` : ""}</span>
              <Button variant="ghost" size="icon-sm" title={s.hidden ? "Show it" : "Hide it (not presented nor downloaded)"} onClick={() => tell(db.update("slide", s.id, { hidden: s.hidden ? 0 : 1 }))}><EyeOffIcon className={cn(s.hidden && "text-primary")} /></Button>
              <Button variant="ghost" size="icon-sm" title="Move up" disabled={i === 0} onClick={() => swap(i, i - 1)}><ArrowUpIcon /></Button>
              <Button variant="ghost" size="icon-sm" title="Move down" disabled={i >= slides.length - 1} onClick={() => swap(i, i + 1)}><ArrowDownIcon /></Button>
              <Button variant="ghost" size="icon-sm" title="Duplicate" onClick={() => add(i, s)}><CopyIcon /></Button>
              <Button variant="ghost" size="icon-sm" title="Delete" onClick={() => confirm("Delete this slide?") && tell(db.remove("slide", s.id))}><Trash2Icon /></Button>
            </div>
            <SlideText key={`m${s.id}`} slide={s} column="markdown" rows={8} />
            <SlideText key={`f${s.id}`} slide={s} column="fields" rows={2} placeholder="The layout's fields, one per line (date: March 2026, label: Confidential…)" />
            <div className="text-[13px] font-medium">Power BI views <span className="font-normal text-muted-foreground">— a report's page or visual (page_name, visual_name), in a slot of the layout (slot) or at a place in inches (x, y, w, h on 13.333 × 7.5)</span></div>
            <DataGrid table="slide_visual" where={{ slide_id: s.id, presentation_id: presentation.id }} columns={["id", "report_id", "page_name", "visual_name", "slot", "x", "y", "w", "h", "position"]} className="max-h-72" empty="No Power BI view on this slide." />
            <div className="text-[13px] font-medium">Their filters</div>
            <DataGrid table="slide_visual_filter" where={{ presentation_id: presentation.id }} className="max-h-60" empty="No filter: each view shows its report as it is." />
          </div>
        </div>
      )}
    </div>
  );
}

/** The Layouts tab: every layout drawn with example content, favorites first; one is used for a new slide. */
function Visual({ templates, onUse }: { templates: Layout[]; onUse: (t: Layout) => void }) {
  return (
    <div className="flex flex-col gap-4 p-6">
      <div className="text-[12.5px] text-muted-foreground">The look of the slides, shared by every presentation: ask the assistant for a new layout or a change (also from an attached PowerPoint or picture), or change its rows in the Library (layout, layout_element). ★ favorites are the assistant's first choice.</div>
      <div className="grid gap-5 lg:grid-cols-2 2xl:grid-cols-3">
        {templates.map((t) => (
          <div key={t.id} className="flex flex-col overflow-hidden rounded-2xl border bg-card">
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
        ))}
      </div>
    </div>
  );
}

function Presenter() {
  const { rows: presentations, current, select } = useElement<PresentationRow>("presenter", "presentation");
  const [tab, setTab] = useState<TabId>("content");
  const templates = useTemplates();
  const { rows: slideRows } = useRows<SlideRow>(current ? "slide" : undefined, { presentation_id: current?.id }, { limit: 1000 });
  const slides = useMemo(() => [...(slideRows ?? [])].sort((a, b) => a.position - b.position || a.id - b.id), [slideRows]);
  const { deck, contents, error } = useDeck(current?.id, slideRows);
  const shown = useMemo(() => (deck ? contents.filter((_, n) => !slides.find((s) => s.id === deck.slides[n])?.hidden) : []), [deck, contents, slides]);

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
            <Button variant="dark" size="sm" asChild><a href={`/api/presentations/${current.id}/pptx`} download><DownloadIcon /> PowerPoint</a></Button>
          </>
        )
      }
      tabs={[
        { id: "content", label: "Content", icon: <PresentationIcon />, count: slides.length || undefined },
        { id: "visual", label: "Layouts", icon: <LayoutTemplateIcon />, count: templates.length || undefined },
        { id: "present", label: "Present", icon: <PlayIcon /> },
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
        <Content presentation={current} slides={slides} deck={deck} contents={contents} templates={templates} />
      ) : tab === "visual" ? (
        <Visual templates={templates} onUse={(t) => tell(db.insert("slide", { presentation_id: current.id, position: (slides.at(-1)?.position ?? 0) + 1, layout_id: t.rowId, ...exampleRow(t) }).then(() => (setTab("content"), toast.success(`Slide "${t.name}" added at the end`))))} />
      ) : (
        <Present slides={shown} templates={deck?.templates ?? templates} />
      )}
    </Workspace>
  );
}
