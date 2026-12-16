/**
 * What only this browser keeps: the files sent to the server (IndexedDB, sent again when the server no longer has
 * them) and small choices (the last item of each screen, the documents chosen in the chat, the assistant's width) in
 * localStorage. Everything else is in the server's database (src/lib/db.ts).
 */
import { createStore, get, set } from "idb-keyval";
import { useSyncExternalStore } from "react";
import type { FileRef } from "@shared/types";
import { upload } from "./api";

/* ---------------------------------- Files ---------------------------------- */

const blobs = createStore("assistant-files", "files");

/** Sends a file to the server and keeps it here (to send it again later). */
export async function keepFile(file: File | Blob, name: string): Promise<FileRef> {
  const ref = await upload(file, name);
  await set(ref.id, { ref, blob: file }, blobs);
  return ref;
}

/** Makes sure the server has these files (sent again from this browser when it lost them). */
export async function ensureFiles(files: FileRef[]) {
  await Promise.all(
    files.map(async (f) => {
      const r = await fetch(`/api/files/${f.id}`, { method: "HEAD" });
      if (r.ok) return;
      const kept = (await get(f.id, blobs)) as { blob: Blob } | undefined;
      if (kept) await upload(kept.blob, f.name, f.id);
    }),
  );
}

/** Keeps a server file in this browser too (e.g. a PowerPoint the AI changed). */
export async function keepServerFile(ref: FileRef) {
  if (await get(ref.id, blobs)) return;
  const blob = await (await fetch(`/api/files/${ref.id}`)).blob();
  await set(ref.id, { ref, blob }, blobs);
}

/* ------------------------------ Local choices ------------------------------ */

const local = new Set<() => void>();
export function readLocal<T>(key: string, fallback: T): T {
  try {
    const v = localStorage.getItem(`hub:${key}`);
    return v === null ? fallback : (JSON.parse(v) as T);
  } catch {
    return fallback;
  }
}
export function writeLocal(key: string, value: unknown) {
  try {
    localStorage.setItem(`hub:${key}`, JSON.stringify(value));
  } catch {}
  local.forEach((l) => l());
}
export function useLocal<T>(key: string, fallback: T): [T, (v: T) => void] {
  const value = useSyncExternalStore(
    (l) => (local.add(l), () => void local.delete(l)),
    () => localStorage.getItem(`hub:${key}`),
  );
  let parsed = fallback;
  try {
    if (value !== null) parsed = JSON.parse(value);
  } catch {}
  return [parsed, (v: T) => writeLocal(key, v)];
}

/** The documents (resources) chosen in a screen's chat: given whole to the assistant at the start of a conversation. */
export const useChosenResources = (screen: string) => useLocal<number[]>(`resources:${screen}`, []);
export const chosenResources = (screen: string) => readLocal<number[]>(`resources:${screen}`, []);
