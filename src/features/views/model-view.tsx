/** A semantic model of the library as its rows: tables, columns (with value examples), measures, relationships. */
import { useState } from "react";
import { DatabaseIcon } from "lucide-react";
import { Empty, Pills } from "@/components/common";
import { DataGrid } from "@/components/data-grid";

const PARTS = [
  { id: "model_table", label: "Tables", columns: ["name", "description", "kind", "row_count", "hidden"] },
  { id: "model_column", label: "Columns", columns: ["table_name", "name", "data_type", "format", "description", "sample_values", "hidden"] },
  { id: "measure", label: "Measures", columns: ["table_name", "name", "expression", "format", "folder", "description"] },
  { id: "relationship", label: "Relationships", columns: ["from_table", "from_column", "to_table", "to_column", "cardinality", "both_directions", "active"] },
] as const;

export function ModelView({ datasetId }: { datasetId?: number | null }) {
  const [part, setPart] = useState<(typeof PARTS)[number]["id"]>("model_table");
  if (!datasetId) return <Empty icon={<DatabaseIcon />} title="No semantic model">This report's model is not in the library (or not readable).</Empty>;
  const p = PARTS.find((x) => x.id === part)!;
  return (
    <div className="flex h-full min-h-0 flex-col gap-3 p-5">
      <Pills value={part} onChange={setPart} options={PARTS.map(({ id, label }) => ({ id, label }))} />
      <DataGrid key={part} table={part} where={{ dataset_id: datasetId }} columns={[...p.columns]} editable={false} className="min-h-0 flex-1" />
    </div>
  );
}
