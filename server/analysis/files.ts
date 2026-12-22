/**
 * CSV and Excel files of a project as SQL tables: a database in memory per set of files, each sheet a table (columns
 * typed from their values) named after its file, the first one also `data`. Kept while the files do not change.
 */
import { Database } from "bun:sqlite";
import { readFile, stat } from "node:fs/promises";
import { baseName } from "@shared/files";
import { sheetsOf } from "../library/markdown";
import { resolvePath, type ProjectRow } from "../projects";

const typeOf = (values: string[]) => {
  const filled = values.filter((v) => v !== "");
  // A code with leading zeros stays a text.
  if (filled.some((v) => /^-?0\d/.test(v))) return "TEXT";
  if (filled.length && filled.every((v) => /^-?\d{1,15}$/.test(v))) return "INTEGER";
  if (filled.length && filled.every((v) => /^-?\d*[.,]?\d+(e-?\d+)?$/i.test(v))) return "REAL";
  return "TEXT";
};
const quoted = (n: string) => `"${n.replace(/"/g, '""')}"`;
/** A table's name from its file: "Ventes 2026.csv" → ventes_2026. */
export const tableName = (s: string) => {
  const n = s.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase().replace(/\W+/g, "_").replace(/^_+|_+$/g, "") || "file";
  return /^\d/.test(n) ? `t_${n}` : n;
};

/** Only a reading statement (the database is in memory, but nothing outside it may be reached). */
export function selectOnly(sql: string) {
  const s = sql.trim().replace(/;\s*$/, "");
  const bare = s.replace(/--[^\n]*|\/\*[\s\S]*?\*\//g, " ").replace(/'(?:[^']|'')*'/g, "''");
  if (!/^\s*(select|with)\b/i.test(bare) || /;|\b(attach|detach|pragma|insert|update|delete|create|drop|alter|vacuum|load_extension|readfile|writefile)\b/i.test(bare)) throw new Error("Only one SELECT is allowed on files.");
  return s;
}

export type FileTables = { db: Database; key: string; tables: { name: string; file: string; columns: string[]; types: string[]; rows: number }[] };
const kept = new Map<string, Promise<FileTables>>();
const MAX_BYTES = 150 * 1024 * 1024;

/** The files ("path" or "path#Sheet") as tables. */
export async function fileTables(project: Pick<ProjectRow, "path">, refs: string[]): Promise<FileTables> {
  const files = await Promise.all(
    refs.map(async (ref) => {
      const [path, sheet] = ref.split("#");
      const abs = resolvePath(project, path);
      const s = await stat(abs).catch(() => undefined);
      if (!s?.isFile()) throw new Error(`No file "${path}" in the project.`);
      if (!/\.(csv|tsv|xlsx|xlsm)$/i.test(path)) throw new Error(`"${path}": only CSV and Excel files are queried.`);
      if (s.size > MAX_BYTES) throw new Error(`"${path}" is too big to query here (${Math.round(s.size / 1e6)} MB): use a script.`);
      return { path, sheet, abs, stamp: `${abs}:${s.size}:${s.mtimeMs}` };
    }),
  );
  const key = files.map((f) => `${f.stamp}#${f.sheet ?? ""}`).join("|");
  const hit = kept.get(key);
  if (hit) return hit;
  const made = load(files, key);
  kept.set(key, made);
  made.catch(() => kept.delete(key));
  // The oldest go (left to the garbage collector: a query may still use them).
  while (kept.size > 12) kept.delete(kept.keys().next().value!);
  return made;
}

async function load(files: { path: string; sheet?: string; abs: string }[], key: string): Promise<FileTables> {
  const db = new Database(":memory:");
  const tables: FileTables["tables"] = [];
  for (const f of files) {
    const sheets = await sheetsOf(f.path, new Uint8Array(await readFile(f.abs)));
    const s = f.sheet ? sheets.find((x) => x.name.toLowerCase() === f.sheet!.toLowerCase()) : (sheets.find((x) => x.rows.length > 1) ?? sheets[0]);
    if (!s) throw new Error(`No sheet "${f.sheet}" in ${f.path} (sheets: ${sheets.map((x) => x.name).join(", ")}).`);
    const [head = [], ...body] = s.rows;
    const columns: string[] = [];
    head.forEach((h, i) => {
      let n = (h || `Column ${i + 1}`).trim().slice(0, 80);
      while (columns.some((c) => c.toLowerCase() === n.toLowerCase())) n += "_";
      columns.push(n);
    });
    if (!columns.length) throw new Error(`"${f.path}" is empty.`);
    let name = tableName(f.sheet ? `${baseName(f.path)}_${f.sheet}` : baseName(f.path));
    while (name === "data" || tables.some((t) => t.name === name)) name += "_";
    const types = columns.map((_, i) => typeOf(body.map((r) => r[i] ?? "")));
    db.exec(`CREATE TABLE ${name} (${columns.map((c, i) => `${quoted(c)} ${types[i]}`).join(", ")})`);
    const insert = db.query(`INSERT INTO ${name} VALUES (${columns.map(() => "?").join(", ")})`);
    db.transaction(() => {
      for (const r of body) insert.run(...columns.map((_, i) => { const v = r[i] ?? ""; return v === "" ? null : types[i] === "TEXT" ? v : Number(v.replace(",", ".")); }));
    })();
    tables.push({ name, file: f.path, columns, types: types.map((t) => t.toLowerCase()), rows: body.length });
  }
  db.exec(`CREATE VIEW data AS SELECT * FROM ${tables[0].name}`);
  return { db, key, tables };
}
