/** What the file tools share: a change of the project kept as a version and told to the screen, a document checked. */
import { readFile } from "node:fs/promises";
import { kindOf, layoutFolder, reportFolderOf } from "@shared/files";
import { checkMdx } from "@shared/mdx";
import { rows } from "@server/db";
import { reportModel } from "@server/elements/report";
import { checkFolder } from "@server/folders/outline";
import { folderFiles, reportOfFolder } from "@server/folders/report";
import { layoutOf, projectDeck } from "@server/presenter/deck";
import { inProject, resolvePath, type ProjectRow } from "@server/projects";
import { beginChange, endChange } from "@server/projects/versions";
import { readTrainer } from "@server/trainer/view";
import type { ToolContext } from "../tool";

/** Runs a change of these paths (none: anything may change), kept as a version; the screen is told what changed. */
export async function changing<T>(ctx: ToolContext, label: string, paths: string[] | undefined, fn: () => Promise<T>): Promise<{ value: T; changed: string[]; partial: boolean }> {
  const t = await beginChange(ctx.project, paths);
  let done: Awaited<ReturnType<typeof endChange>> | undefined;
  const end = async () => {
    done = await endChange(t, { label, conversationId: ctx.conversation.id });
    if (done.changed.length) ctx.effect("files", done.changed);
  };
  try {
    const value = await fn();
    await end();
    return { value, changed: done!.changed, partial: done!.partial };
  } catch (e) {
    await end().catch(() => undefined);
    throw e;
  }
}

export const visualTypes = () => new Set(rows<{ visual_type: string }>("SELECT DISTINCT visual_type FROM visual_role").map((r) => r.visual_type));

/** What is wrong in a document just written ("" when nothing is, or when its kind is not checked). */
export async function checkDocument(project: ProjectRow, raw: string): Promise<string> {
  const path = inProject(project, raw);
  const text = () => readFile(resolvePath(project, path), "utf8").then((t) => t.replace(/^\uFEFF/, ""));
  const say = (what: string, list: string[]) => (list.length ? `${what}: ${list.slice(0, 12).join(" | ")}${list.length > 12 ? ` (+${list.length - 12})` : ""}` : "");
  try {
    const report = reportFolderOf(path);
    if (report) {
      const r = reportOfFolder(resolvePath(project, report.folder));
      const { errors, warnings } = checkFolder(await folderFiles(r), [report.inside], { model: reportModel(r.dataset_id), visualTypes: visualTypes() });
      return [say("Errors to fix", errors), say("Warnings", warnings)].filter(Boolean).join("\n");
    }
    const kind = kindOf(path);
    if (kind === "trainer") await readTrainer(project, path);
    else if (kind === "analysis") return say("Errors to fix", checkMdx(await text()).errors);
    else if (kind === "presenter") return say("To fix", (await projectDeck(project, path)).errors);
    else if (kind === "json") {
      const t = await text();
      if (/-layout\/[^/]+\.json$/i.test(path)) layoutOf(t, path.split("/").pop()!.replace(/\.json$/i, ""));
      else if (t.trim() && !/\.jsonc$/i.test(path)) JSON.parse(t);
    }
  } catch (e) {
    return `Error to fix: ${e instanceof Error ? e.message : String(e)}`;
  }
  return "";
}

/** The files a change of this document may touch (a presentation: its layouts too). */
export const withParts = (path: string) => (kindOf(path) === "presenter" ? [path, layoutFolder(path)] : [path]);
