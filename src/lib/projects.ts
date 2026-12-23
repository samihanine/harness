/**
 * The projects and their folders as the screen sees them: the list, a folder's tree (read again every few seconds and
 * after each change, so another program's changes show too), and the addresses of its files.
 */
import { useCallback, useEffect, useMemo, useState, useSyncExternalStore } from "react";
import type { TreeEntry } from "@shared/files";
import { errorText, get } from "./api";

export type Project = { id: number; name: string; path: string; kind: "project" | "scratch" | "teams"; managed: number; instructions: string | null; favorites: string | null; excluded: string | null; commands: number; pinned: number; conversations?: number; missing?: boolean };

/* ------------------------------------------ Changes ------------------------------------------ */

let version = 0;
const listeners = new Set<() => void>();
/** Projects, conversations or files changed here: the mounted lists and trees are read again. */
export const projectsChanged = () => (version++, listeners.forEach((l) => l()));
export const useProjectsVersion = () => useSyncExternalStore((l) => (listeners.add(l), () => void listeners.delete(l)), () => version);

export function useProjects() {
  const v = useProjectsVersion();
  const [projects, setProjects] = useState<Project[]>();
  useEffect(() => void get<Project[]>("/projects").then(setProjects, () => setProjects((p) => p ?? [])), [v]);
  return projects;
}

export function useProject(id: number | undefined) {
  const v = useProjectsVersion();
  const [project, setProject] = useState<Project>();
  const [error, setError] = useState<string>();
  useEffect(() => {
    if (!id) return setProject(undefined);
    let gone = false;
    get<Project>(`/projects/${id}`).then((p) => !gone && (setProject(p), setError(undefined)), (e) => !gone && (setProject(undefined), setError(errorText(e))));
    return () => void (gone = true);
  }, [id, v]);
  return { project: project?.id === id ? project : undefined, error };
}

/* ------------------------------------------ Files ------------------------------------------ */

/** The address of a project's route about a path. */
export const at = (project: number, what: string, path?: string, more?: Record<string, string | number | undefined>) => {
  const q = new URLSearchParams(path === undefined ? {} : { path });
  for (const [k, v] of Object.entries(more ?? {})) if (v !== undefined) q.set(k, String(v));
  return `/projects/${project}/${what}${q.size ? `?${q}` : ""}`;
};
export const fileUrl = (project: number, path: string, more?: Record<string, string | number | undefined>) => `/api${at(project, "file", path, more)}`;

export type Tree = { entries: TreeEntry[]; truncated: boolean; error?: string; loaded: boolean; versionOf: (path: string) => string | undefined };
const EMPTY = { entries: [] as TreeEntry[], truncated: false, loaded: false };

/** A project's tree, kept up to date. `versionOf(path)`: changes when the file does. */
export function useTree(project: number | undefined): Tree {
  const v = useProjectsVersion();
  const [tree, setTree] = useState<Omit<Tree, "versionOf"> & { of?: number }>(EMPTY);
  useEffect(() => {
    if (!project) return setTree(EMPTY);
    let gone = false;
    let last = "";
    const read = async () => {
      if (document.hidden) return;
      try {
        const t = await get<{ entries: TreeEntry[]; truncated: boolean }>(at(project, "tree"));
        const key = JSON.stringify(t);
        if (!gone && key !== last) (last = key), setTree({ ...t, loaded: true, of: project });
      } catch (e) {
        last = "";
        if (!gone) setTree({ ...EMPTY, loaded: true, error: errorText(e), of: project });
      }
    };
    void read();
    const t = setInterval(() => void read(), 4000);
    return () => ((gone = true), clearInterval(t));
  }, [project, v]);
  const shown = tree.of === project ? tree : EMPTY;
  const versions = useMemo(() => new Map(shown.entries.map((e) => [e.path, `${e.modified ?? 0}:${e.size ?? 0}`])), [shown]);
  const versionOf = useCallback((path: string) => versions.get(path), [versions]);
  return { ...shown, versionOf };
}
