/**
 * A report's definition as its rows: pages, visuals (place, fields, formatting), filters, bookmarks, report measures.
 * An embedded-only report (no right to read its definition) shows what its embed gives: pages, visuals, fields, filters.
 */
import { useState } from "react";
import { FileJsonIcon } from "lucide-react";
import { Empty, Pills } from "@/components/common";
import { DataGrid } from "@/components/data-grid";

/** What an embed gives (the rest needs the definition). */
const EMBED_PARTS = ["page", "visual", "visual_field", "filter"];

const PARTS = [
  { id: "page", label: "Pages", columns: ["id", "name", "display_name", "position", "width", "height", "hidden"] },
  { id: "visual", label: "Visuals", columns: ["id", "page_id", "name", "type", "title", "x", "y", "z", "width", "height", "hidden", "group_name"] },
  { id: "visual_field", label: "Fields", columns: undefined },
  { id: "visual_property", label: "Formatting", columns: undefined },
  { id: "filter", label: "Filters", columns: undefined },
  { id: "bookmark", label: "Bookmarks", columns: undefined },
  { id: "report_measure", label: "Report measures", columns: undefined },
] as const;

/** `editable`: the user's own report (Builder): its cells can be changed like the assistant does. */
export function StructureView({ reportId, detail, editable = false }: { reportId?: number; detail?: string; editable?: boolean }) {
  const [part, setPart] = useState<(typeof PARTS)[number]["id"]>("page");
  if (!reportId) return <Empty icon={<FileJsonIcon />} title="No report" />;
  const embed = detail === "embed";
  const parts = embed ? PARTS.filter((x) => EMBED_PARTS.includes(x.id)) : PARTS;
  const p = parts.find((x) => x.id === part) ?? parts[0];
  const write = editable && !embed;
  return (
    <div className="flex h-full min-h-0 flex-col gap-3 p-5">
      <Pills value={p.id} onChange={setPart} options={parts.map(({ id, label }) => ({ id, label }))} />
      {embed && <div className="text-[12.5px] text-muted-foreground">Embedded only: your access does not give its definition, so this is what Power BI's embed shows (pages, visuals with their fields, filters and slicer selections) — no formatting, bookmarks or report measures. Refresh it in the Library to read it again.</div>}
      <DataGrid key={p.id} table={p.id} where={{ report_id: reportId }} columns={p.columns ? [...p.columns] : undefined} editable={write} canAdd={write} canDelete={write} className="min-h-0 flex-1" />
    </div>
  );
}
