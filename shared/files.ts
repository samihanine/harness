/**
 * What a file of a project is, by its name — the app's own documents are ordinary files of the folder:
 * `Sales-trainer.json` (a library report with its page, slicers and filters), `Sales.Report/` (a Power BI report as
 * PBIR files: the Builder), `Review-presenter.md` (slides as markdown) with its layouts in `Review-layout/` (one JSON
 * each), `Budget.xlsx`, `data.csv`, `Analysis.mdx` (a page of live queries, tables and charts). Any other file opens too.
 */
export const DOC_KINDS = ["trainer", "builder", "presenter", "layouts", "excel", "csv", "analysis", "markdown", "json", "image", "pdf", "office", "text", "file", "folder"] as const;
export type DocKind = (typeof DOC_KINDS)[number];

/** The documents the "New document" dialog and `create_document` make. */
export const NEW_KINDS = ["trainer", "builder", "presenter", "excel", "csv", "analysis", "markdown"] as const;
export type NewKind = (typeof NEW_KINDS)[number];

export const TEXT_FILE = /(^|\/)(\.[a-z]+rc|\.gitignore|\.platform|dockerfile|makefile|license|readme)$|\.(txt|md|mdx|markdown|json|jsonc|jsonl|ndjson|csv|tsv|log|xml|html?|css|scss|js|mjs|cjs|jsx|ts|tsx|py|sql|dax|m|pq|tmdl|yaml|yml|ini|cfg|conf|toml|env|sh|ps1|bat|r|rb|go|rs|java|kt|cs|c|h|cpp|php|swift|svg|vtt|srt|tex|pbir|pbip|pbism|ipynb)$/i;
export const IMAGE_FILE = /\.(png|jpe?g|gif|webp|svg|bmp|ico|avif)$/i;

export const fileName = (path: string) => path.split("/").filter(Boolean).pop() ?? path;
export const folderOf = (path: string) => path.split("/").slice(0, -1).join("/");

export function kindOf(path: string, dir = false): DocKind {
  const n = fileName(path);
  if (/\.Report$/i.test(n)) return "builder";
  if (dir) return /-layout$/i.test(n) ? "layouts" : "folder";
  if (/-trainer\.json$/i.test(n)) return "trainer";
  if (/-presenter\.md$/i.test(n)) return "presenter";
  if (/\.(xlsx|xlsm)$/i.test(n)) return "excel";
  if (/\.(csv|tsv)$/i.test(n)) return "csv";
  if (/\.mdx$/i.test(n)) return "analysis";
  if (/\.(md|markdown)$/i.test(n)) return "markdown";
  if (/\.(json|jsonc|pbir)$/i.test(n)) return "json";
  if (IMAGE_FILE.test(n)) return "image";
  if (/\.pdf$/i.test(n)) return "pdf";
  if (/\.(docx|doc|pptx|ppt|xls|odt|odp|ods|rtf)$/i.test(n)) return "office";
  if (TEXT_FILE.test(n)) return "text";
  return "file";
}

/** A document's name without what its kind adds ("Sales-trainer.json" → "Sales"). */
export const baseName = (path: string) => fileName(path).replace(/(-trainer\.json|-presenter\.md|-layout|\.[^.]+)$/i, "");

/** The file (or folder) a new document of this kind is. */
export const newPath = (kind: NewKind, name: string, folder = "") => {
  const n = name.replace(/[\\/:*?"<>|]/g, " ").replace(/\s+/g, " ").trim().slice(0, 100) || "Untitled";
  const file = { trainer: `${n}-trainer.json`, builder: `${n}.Report`, presenter: `${n}-presenter.md`, excel: `${n}.xlsx`, csv: `${n}.csv`, analysis: `${n}.mdx`, markdown: `${n}.md` }[kind];
  return folder ? `${folder.replace(/\/$/, "")}/${file}` : file;
};

/** The folder of a presentation's own layouts ("Review-presenter.md" → "Review-layout"). */
export const layoutFolder = (presenter: string) => presenter.replace(/-presenter\.md$/i, "-layout");

/** Where a path is inside a report folder: the folder and the file in it. */
export function reportFolderOf(path: string): { folder: string; inside: string } | undefined {
  const parts = path.split("/");
  const i = parts.findIndex((p) => /\.Report$/i.test(p));
  return i < 0 ? undefined : { folder: parts.slice(0, i + 1).join("/"), inside: parts.slice(i + 1).join("/") };
}

/** An entry of a project's tree. */
export type TreeEntry = { path: string; dir?: boolean; size?: number; modified?: number };

/** A library report as a `-trainer.json` file keeps it: the report and what is shown of it. */
export type TrainerFilter = { field: string; operator: string; values: unknown[] };
export type TrainerFile = {
  /** The report's Power BI link. */
  url: string;
  name?: string;
  /** The page shown (its name). */
  page?: string;
  /** Slicers by visual name; report and page filters. */
  slicers?: (TrainerFilter & { visual: string; title?: string })[];
  filters?: (TrainerFilter & { scope: "page" | "report" })[];
};
