/** A report's definition as its rows: pages, visuals (place, fields, formatting), filters, bookmarks, report measures. */
import { useState } from "react";
import { FileJsonIcon } from "lucide-react";
import { Empty, Pills } from "@/components/common";
import { DataGrid } from "@/components/data-grid";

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
  if (detail === "embed") return <Empty icon={<FileJsonIcon />} title="Shown only">Its definition could not be read with your access (it is embedded as is): the assistant sees it through pictures and its data.</Empty>;
  const p = PARTS.find((x) => x.id === part)!;
  return (
    <div className="flex h-full min-h-0 flex-col gap-3 p-5">
      <Pills value={part} onChange={setPart} options={PARTS.map(({ id, label }) => ({ id, label }))} />
      <DataGrid key={part} table={part} where={{ report_id: reportId }} columns={p.columns ? [...p.columns] : undefined} editable={editable} canAdd={editable} canDelete={editable} className="min-h-0 flex-1" />
    </div>
  );
}
