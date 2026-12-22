/** A report page or one visual, live, inside an analysis. */
import { useEffect, useMemo, useState } from "react";
import type { Ref } from "@shared/types";
import { parseLink, pbiFilters } from "@shared/links";
import { parseFilters, type Props } from "@shared/mdx";
import { ErrorBox, Loading } from "@/components/common";
import { powerbi, useEmbed } from "@/features/powerbi/embed";
import { errorText } from "@/lib/api";
import { embedRef, readTable, type ReportRow } from "@/lib/db";

const splitField = (f: string) => {
  const m = f.match(/^(?:'((?:[^']|'')+)'|([^\s\[]+))\[([^\]]+)\]$/);
  if (!m) throw new Error(`filters: ${f} is not a column written 'Table'[Column]`);
  return { table: (m[1] ?? m[2]).replace(/''/g, "'"), column: m[3] };
};

export function PowerBiFrame({ props: p }: { props: Props }) {
  const [ref, setRef] = useState<Ref>();
  const [error, setError] = useState<string>();
  const source = String(p.report ?? "");
  useEffect(() => {
    let gone = false;
    setError(undefined);
    void (async () => {
      const link = /^https?:/i.test(source) ? parseLink(source) : undefined;
      const id = /^\d+$/.test(source) ? Number(source) : undefined;
      if (link?.report) return void (!gone && setRef({ id: link.report, groupId: link.groupId, appId: link.appId }));
      const row = (await readTable<ReportRow>("report", id ? { id } : { pbi_id: source })).rows[0];
      if (!gone) row?.pbi_id ? setRef(embedRef(row)) : setError(`No report "${source}" in the library.`);
    })().catch((e) => !gone && setError(errorText(e)));
    return () => void (gone = true);
  }, [source]);
  const embed = useEmbed(ref);
  const filters = useMemo(() => {
    try {
      return pbiFilters(parseFilters(p.filters).map((f) => ({ ...splitField(f.field), operator: f.operator, values: f.values })));
    } catch (e) {
      return e instanceof Error ? e : [];
    }
  }, [p.filters]);
  useEffect(() => {
    const report = embed.report;
    if (!report) return;
    void (async () => {
      const { pbi } = await powerbi();
      const pages = await report.getPages();
      const page = p.page ? pages.find((x) => x.name === p.page || x.displayName.toLowerCase() === String(p.page).toLowerCase()) : pages.find((x) => x.isActive);
      if (!page) throw new Error(`No page "${p.page}" (${pages.map((x) => x.displayName).join(", ")})`);
      if (!page.isActive) await page.setActive();
      if (filters instanceof Error) throw filters;
      if (filters.length) await report.updateFilters(pbi.models.FiltersOperations.Replace, filters as never);
      const panes = { filters: { visible: false }, pageNavigation: { visible: !p.page && !p.visual } };
      if (!p.visual) return void (await report.updateSettings({ panes }));
      const v = (await page.getVisuals()).find((x) => x.name === p.visual || x.title === p.visual);
      if (!v) throw new Error(`No visual "${p.visual}" on this page`);
      // The page cut to this visual, the others hidden.
      const { VisualContainerDisplayMode: Mode, LayoutType, DisplayOption, PageSizeType } = pbi.models;
      const { width = 400, height = 300 } = v.layout;
      await report.updateSettings({
        panes,
        layoutType: LayoutType.Custom,
        customLayout: { pageSize: { type: PageSizeType.Custom, width, height } as never, displayOption: DisplayOption.FitToPage, pagesLayout: { [page.name]: { defaultLayout: { displayState: { mode: Mode.Hidden } }, visualsLayout: { [v.name]: { x: 0, y: 0, z: 1, width, height, displayState: { mode: Mode.Visible } } } } } },
      });
    })().catch((e) => setError(errorText(e)));
  }, [embed.report]); // eslint-disable-line react-hooks/exhaustive-deps
  const height = Math.max(150, Math.min(1600, Number(p.height) || 420));
  return (
    <div className="relative overflow-hidden rounded-2xl border" style={{ height }}>
      <div ref={embed.element} className="h-full w-full [&_iframe]:border-0" />
      {(embed.loading || (!ref && !error)) && <div className="absolute inset-0"><Loading label="Loading the report…" /></div>}
      {(error ?? embed.error) && <div className="absolute inset-x-4 top-4"><ErrorBox>{error ?? embed.error}</ErrorBox></div>}
    </div>
  );
}
