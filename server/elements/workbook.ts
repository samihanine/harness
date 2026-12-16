/**
 * Workbooks changed in SQL (the Library's grid, an assistant): only their name and description; the file is changed
 * with the Excel tools. A workbook removed takes its files with it.
 */
import { onChange } from "../db/sql";
import { removeWorkbookFiles } from "../workbook/engine";

onChange("workbook", {
  check: (_conn, changes) => {
    for (const c of changes) {
      if (c.op === "insert") throw new Error("A workbook is uploaded on the Excel screen (or made with create_workbook), not inserted in SQL.");
      if (c.op !== "update") continue;
      const bad = Object.keys(c.after!).filter((k) => JSON.stringify(c.after![k]) !== JSON.stringify(c.before![k]) && !["name", "description", "updated_at"].includes(k));
      if (bad.length) throw new Error(`workbook ${c.after!.id}: ${bad.join(", ")} cannot be changed in SQL (the Excel tools change the file); only name and description.`);
    }
  },
  apply: async (changes) => {
    for (const c of changes.filter((x) => x.op === "delete")) await removeWorkbookFiles(Number(c.before!.id));
  },
});
