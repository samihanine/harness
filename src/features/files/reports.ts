/**
 * The Power BI reports on screen, by file: a trainer's or a report folder's tab registers its embed here, and the
 * assistant's browser actions (`file`: the path they are about) reach it — the tab is opened and waited for if needed.
 */
import type { BrowserActions } from "@/lib/chat";
import type { Report } from "@/features/powerbi/embed";
import { reportActions } from "@/tools/browser/report-actions";

type Shown = { report: () => Report | undefined; ready: () => Promise<void> };
const shown = new Map<string, Shown>();
const keyOf = (project: number, path: string) => `${project}:${path}`;

export function registerReport(project: number, path: string, r: Shown) {
  const key = keyOf(project, path);
  shown.set(key, r);
  return () => void (shown.get(key) === r && shown.delete(key));
}

/** The actions of the server on the reports of a project; `show`: opens the file's tab (it is then drawn). */
export function projectReportActions(project: () => number | undefined, show: (path: string) => void): BrowserActions {
  const names = Object.keys(reportActions(() => undefined));
  const find = async (path: string) => {
    const here = project();
    if (!here || !shown.has(keyOf(here, path))) show(path);
    const until = Date.now() + 15_000;
    for (;;) {
      const p = project();
      const r = p ? shown.get(keyOf(p, path)) : undefined;
      if (r) return r;
      if (Date.now() > until) throw new Error(`${path} is not shown on screen.`);
      await new Promise((ok) => setTimeout(ok, 200));
    }
  };
  return Object.fromEntries(
    names.map((name) => [
      name,
      async ({ file, ...args }: { file?: string } & Record<string, unknown> = {}) => {
        if (!file) throw new Error("Which file? (no path given)");
        const r = await find(file);
        return reportActions(r.report, r.ready)[name](args);
      },
    ]),
  );
}

/* A report folder imported again by the server (after the assistant's change), or refused by Power BI: its tab follows. */
type Note = { path: string; error?: string };
const watchers = new Set<(n: Note) => void>();
export const reportNote = (n: Note) => watchers.forEach((w) => w(n));
export const onReportNote = (path: string, f: (n: Note) => void) => {
  const w = (n: Note) => void (n.path === path && f(n));
  watchers.add(w);
  return () => void watchers.delete(w);
};
