/**
 * DAX Studio's command line (dscmd.exe, open source, installed with DAX Studio): what the Power BI API does not give —
 * the formula engine / storage engine times of a query, cold and warm, the size of a model's tables and columns
 * (VertiPaq Analyzer), exports. It talks to a model through its workspace's XMLA endpoint (Fabric, Premium, PPU) with the
 * app's own sign-in, given in the environment and never on the command line, or to a report open in Power BI Desktop.
 */
import { existsSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import type { Ref } from "@shared/types";
import { parseCsv } from "../library/markdown";
import { accessToken } from "../ms/auth";
import { pbi } from "../ms/api";

/** Where a query runs: a model of the service, or a file open in Power BI Desktop ("Sales.pbix"). */
export type Target = { ref: Ref } | { desktop: string };

export const INSTALL = "DAX Studio is not on this computer: install it (daxstudio.org, 3.6 or later), or set HUB_DSCMD to the path of dscmd.exe in .env.";

/** dscmd.exe: HUB_DSCMD, else where DAX Studio is installed (for everyone or for the user), else the PATH. */
export function dscmdPath(): string | undefined {
  const { HUB_DSCMD, ProgramFiles, LOCALAPPDATA } = process.env;
  if (HUB_DSCMD) return existsSync(HUB_DSCMD) ? HUB_DSCMD : undefined;
  const at = [ProgramFiles && join(ProgramFiles, "DAX Studio", "dscmd.exe"), LOCALAPPDATA && join(LOCALAPPDATA, "Programs", "DAX Studio", "dscmd.exe")];
  return at.find((p) => p && existsSync(p)) || Bun.which("dscmd") || undefined;
}

/** The workspaces' names (the XMLA address is made of it) and the models' (its catalog). */
const names = new Map<string, Promise<string>>();
const nameOf = (path: string) => {
  const known = names.get(path);
  if (known) return known;
  const read = pbi<{ name?: string; value?: { name: string }[] }>(path).then((r) => r.name ?? r.value?.[0]?.name ?? Promise.reject(new Error(`No name at ${path}.`)));
  names.set(path, read);
  read.catch(() => names.delete(path));
  return read;
};

async function connection(t: Target): Promise<{ args: string[]; env: Record<string, string> }> {
  if ("desktop" in t) return { args: ["-s", t.desktop], env: {} };
  if (!t.ref.groupId) throw new Error("This model's workspace is not known (My workspace, or an app): DAX Studio reaches the models of a Fabric / Premium workspace. Add the model by its link in its workspace, or open its .pbix in Power BI Desktop (desktop).");
  const [workspace, model, token] = await Promise.all([
    nameOf(`/groups?$filter=${encodeURIComponent(`id eq '${t.ref.groupId}'`)}`),
    nameOf(`/groups/${t.ref.groupId}/datasets/${t.ref.id}`),
    accessToken("powerbi"),
  ]);
  return { args: ["-s", `powerbi://api.powerbi.com/v1.0/myorg/${workspace}`, "-d", model], env: { DSCMD_PASSWORD: token } };
}

/** What dscmd printed, without its colours, its log lines' times and its boxes. */
const said = (text: string) => text.replace(/\x1b\[[0-9;?]*[A-Za-z]/g, "").replace(/[─│┌┐└┘├┤┬┴┼]+/g, " ").split(/\r?\n/).map((l) => l.trim()).filter(Boolean).slice(-12).join("\n");

/** Runs dscmd (`seconds` at most); its text when it worked, else an error that says what to do. */
export async function dscmd(command: string[], target: Target, o: { seconds?: number; signal?: AbortSignal } = {}): Promise<string> {
  const exe = dscmdPath();
  if (!exe) throw new Error(INSTALL);
  const { args, env } = await connection(target);
  const { DSCMD_USER: _user, DSCMD_PASSWORD: _password, ...rest } = process.env;
  const p = Bun.spawn([exe, ...command, ...args], { env: { ...rest, DSCMD_NON_INTERACTIVE: "1", ...env }, stdout: "pipe", stderr: "pipe", stdin: "ignore", windowsHide: true });
  let stopped = "";
  const stop = (why: string) => ((stopped ||= why), p.kill());
  const timer = setTimeout(() => stop(`did not finish in ${o.seconds ?? 180} s`), (o.seconds ?? 180) * 1000);
  const onAbort = () => stop("was stopped");
  o.signal?.addEventListener("abort", onAbort, { once: true });
  if (o.signal?.aborted) onAbort();
  const [out, err, code] = await Promise.all([new Response(p.stdout).text(), new Response(p.stderr).text(), p.exited]);
  clearTimeout(timer);
  o.signal?.removeEventListener("abort", onAbort);
  if (stopped) throw new Error(`DAX Studio ${stopped}.`);
  const text = said(`${out}\n${err}`);
  if (code) {
    const hint = /unknown command|no such command/i.test(text) ? " → This DAX Studio is too old (3.6 or later is needed): update it."
      : /xmla|not enabled|disabled|premium|capacity/i.test(text) ? " → The workspace must be on a Fabric / Premium / PPU capacity with its XMLA endpoint on."
      : /unauthori[sz]ed|forbidden|denied|\b40[13]\b/i.test(text) ? " → Reading a model this way needs the Build permission; its traces, a contributor of the workspace." : "";
    throw new Error(`DAX Studio failed (${code}): ${text}${hint}`);
  }
  return text;
}

/** Runs `fn` with a temporary folder, removed after it. */
export async function inTemp<T>(fn: (dir: string) => Promise<T>): Promise<T> {
  const dir = await mkdtemp(join(tmpdir(), "assistant-dax-"));
  try {
    return await fn(dir);
  } finally {
    await rm(dir, { recursive: true, force: true }).catch(() => undefined);
  }
}

/* ------------------------------------------ Server timings ------------------------------------------ */

/** A run of a query, in milliseconds. */
export type Timing = { cache: "Cold" | "Warm"; total: number; fe: number; se: number; seQueries: number; seCpu: number; cpu: number; seCache: number; rows: number; error?: string };

/** The runs of dscmd's benchmark file (its summary, computed again here, is left out). */
export function timingsOf(csv: string): Timing[] {
  const [head, ...lines] = parseCsv(csv.replace(/^\uFEFF/, "").split(/\r?\n\s*\r?\n|\r?\n# Summary/)[0], ",").filter((l) => l.some((c) => c.trim()));
  const at = (l: string[], name: string) => l[head.findIndex((h) => h.trim() === name)] ?? "";
  const n = (l: string[], name: string) => Number(at(l, name)) || 0;
  return lines.map((l) => ({
    cache: at(l, "Cache") === "Cold" ? "Cold" : "Warm", total: n(l, "TotalDuration_ms"), fe: n(l, "FormulaEngineDuration_ms"), se: n(l, "StorageEngineDuration_ms"),
    seQueries: n(l, "StorageEngineQueryCount"), seCpu: n(l, "StorageEngineCpu_ms"), cpu: n(l, "TotalCpu_ms"), seCache: n(l, "VertipaqCacheMatches"), rows: n(l, "RowCount"), ...(at(l, "Error").trim() ? { error: at(l, "Error").trim() } : {}),
  }));
}

/** A query run cold (the model's cache emptied first) and warm. `traced`: false when only the whole time could be measured. */
export async function benchmark(target: Target, query: string, o: { cold: number; warm: number; role?: string; user?: string; signal?: AbortSignal }) {
  return inTemp(async (dir) => {
    const file = join(dir, "query.dax"), out = join(dir, "times.csv");
    await writeFile(file, query);
    const text = await dscmd(["benchmark", out, "-f", file, "--cold", String(o.cold), "--warm", String(o.warm), ...(o.role ? ["--role", o.role] : []), ...(o.user ? ["--effective-user", o.user] : [])], target, { seconds: 300, signal: o.signal });
    const runs = timingsOf(await readFile(out, "utf8"));
    const failed = runs.find((r) => r.error);
    if (!runs.length || (failed && runs.every((r) => r.error))) throw new Error(`The query failed: ${failed?.error ?? text}`);
    return { runs: runs.filter((r) => !r.error), traced: !/trace unavailable/i.test(text) && runs.some((r) => r.fe || r.se || r.seQueries) };
  });
}

/** The rows of a query through XMLA (for the models the API refuses). */
export async function xmlaRows(target: Target, query: string, signal?: AbortSignal): Promise<Record<string, string>[]> {
  return inTemp(async (dir) => {
    const file = join(dir, "query.dax"), out = join(dir, "rows.csv");
    await writeFile(file, query);
    await dscmd(["file", out, "-f", file, "-t", "UTF8CSV"], target, { signal });
    const [head = [], ...lines] = parseCsv((await readFile(out, "utf8")).replace(/^\uFEFF/, ""), ",").filter((l) => l.some((c) => c !== ""));
    return lines.map((l) => Object.fromEntries(head.map((h, i) => [h.replace(/^.*\[(.*)\]$/, "$1"), l[i] ?? ""])));
  });
}

/* ------------------------------------------ Model size ------------------------------------------ */

export type ModelSize = { tables: { name: string; rows: number; size: number; violations: number }[]; columns: { table: string; name: string; size: number; dictionary: number; cardinality: number; encoding: string; type: string; used: boolean }[] };

/** The tables and columns of a .vpax file (a zip whose DaxVpaView.json is VertiPaq Analyzer's view), the biggest first. */
export async function sizesOf(vpax: Uint8Array): Promise<ModelSize> {
  const file = (await JSZip.loadAsync(vpax)).file(/DaxVpaView\.json$/i)[0];
  if (!file) throw new Error("This .vpax file has no VertiPaq Analyzer view.");
  const view = JSON.parse((await file.async("string")).replace(/^\uFEFF/, "")) as { Tables?: Record<string, any>[]; Columns?: Record<string, any>[] };
  return {
    tables: (view.Tables ?? []).map((t) => ({ name: t.TableName, rows: t.RowsCount ?? 0, size: t.TableSize ?? 0, violations: t.ReferentialIntegrityViolationCount ?? 0 })).sort((a, b) => b.size - a.size),
    columns: (view.Columns ?? []).filter((c) => !c.IsRowNumber).map((c) => ({ table: c.TableName, name: c.ColumnName, size: c.TotalSize ?? 0, dictionary: c.DictionarySize ?? 0, cardinality: c.ColumnCardinality ?? 0, encoding: c.Encoding ?? "", type: c.DataType ?? "", used: c.IsReferenced !== false })).sort((a, b) => b.size - a.size),
  };
}
