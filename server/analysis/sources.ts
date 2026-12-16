/**
 * Uploaded data as a source of an analysis: an Excel sheet or a CSV file becomes a SQL table of its own (raw_<source
 * id>, columns typed from their values), queried by the analysis's tables (and by the AI with SELECT).
 */
import { readStoredFile } from "../files";
import { run, sqlite } from "../db";
import { sheetsOf } from "../library/markdown";

const typeOf = (values: string[]) => {
  const filled = values.filter((v) => v !== "");
  if (filled.length && filled.every((v) => /^-?\d+$/.test(v))) return "INTEGER";
  if (filled.length && filled.every((v) => /^-?\d*[.,]?\d+(e-?\d+)?$/i.test(v))) return "REAL";
  return "TEXT";
};

/** Imports a file's sheet (the first when not said) as a raw source of an analysis; returns the source's id. */
export async function importFile(analysisId: number, fileId: string, sheet?: string) {
  const f = await readStoredFile(fileId);
  const sheets = await sheetsOf(f.ref.name, f.data);
  const s = sheet ? sheets.find((x) => x.name.toLowerCase() === sheet.toLowerCase()) : sheets.find((x) => x.rows.length > 1) ?? sheets[0];
  if (!s) throw new Error(`No sheet "${sheet}" in ${f.ref.name} (sheets: ${sheets.map((x) => x.name).join(", ")})`);
  const [head = [], ...body] = s.rows;
  const names: string[] = [];
  head.forEach((h, i) => {
    let n = (h || `Column ${i + 1}`).trim().slice(0, 60);
    while (names.includes(n)) n += "_";
    names.push(n);
  });
  const types = names.map((_, i) => typeOf(body.slice(0, 2000).map((r) => r[i] ?? "")));
  const id = sqlite
    .query<{ id: number }, any[]>("INSERT INTO source (analysis_id, type, name, file_id, sheet, row_count, columns) VALUES (?, 'raw_data', ?, ?, ?, ?, ?) RETURNING id")
    .get(analysisId, `${f.ref.name}${sheets.length > 1 ? ` · ${s.name}` : ""}`, fileId, s.name, body.length, names.map((n, i) => `${n} ${types[i].toLowerCase()}`).join(", "))!.id;
  const table = `raw_${id}`;
  const q = (n: string) => `"${n.replace(/"/g, '""')}"`;
  sqlite.transaction(() => {
    sqlite.exec(`CREATE TABLE ${table} (${names.map((n, i) => `${q(n)} ${types[i]}`).join(", ")})`);
    const insert = sqlite.query(`INSERT INTO ${table} VALUES (${names.map(() => "?").join(", ")})`);
    for (const r of body) insert.run(...names.map((_, i) => {
      const v = r[i] ?? "";
      if (v === "") return null;
      return types[i] === "TEXT" ? v : Number(v.replace(",", "."));
    }));
    run("UPDATE source SET raw_table = ? WHERE id = ?", table, id);
  })();
  return id;
}

/** A raw table dropped with its source (sources removed in SQL leave their table: cleaned here). */
export function dropOrphanRawTables() {
  const tables = sqlite.query<{ name: string }, []>("SELECT name FROM sqlite_master WHERE type = 'table' AND name GLOB 'raw_[0-9]*'").all();
  const used = new Set(sqlite.query<{ raw_table: string }, []>("SELECT raw_table FROM source WHERE raw_table IS NOT NULL").all().map((r) => r.raw_table));
  for (const t of tables) if (!used.has(t.name)) sqlite.exec(`DROP TABLE ${t.name}`);
}
