/**
 * The server's database as the screens see it (GET /api/db/<table>: the rows the user may see, through the same SQL
 * as the assistant). Every read is kept up to date: a change made here, or by the assistant (a tool step ended), reads
 * the mounted tables again.
 */
import { useCallback, useEffect, useState, useSyncExternalStore } from "react";
import { del, errorText, get, patch, post } from "./api";

export type Column = { name: string; type: string; notnull: boolean; pk: boolean; default: string | null };
export type TableRows<T = Record<string, unknown>> = { table: string; key: string; columns: Column[]; readOnly: boolean; rows: T[]; total: number };

let version = 0;
const listeners = new Set<() => void>();
/** The tables changed (here or by the assistant): every mounted read is done again. */
export const dbChanged = () => (version++, listeners.forEach((l) => l()));
const useVersion = () => useSyncExternalStore((l) => (listeners.add(l), () => void listeners.delete(l)), () => version);

const query = (where: Record<string, string | number | undefined> = {}, o: { search?: string; limit?: number; offset?: number } = {}) => {
  const q = new URLSearchParams();
  for (const [k, v] of Object.entries(where)) if (v !== undefined) q.set(k, String(v));
  if (o.search) q.set("search", o.search);
  if (o.limit) q.set("limit", String(o.limit));
  if (o.offset) q.set("offset", String(o.offset));
  return q.toString();
};

export const readTable = <T = Record<string, unknown>,>(table: string, where?: Record<string, string | number | undefined>, o?: { search?: string; limit?: number; offset?: number }) =>
  get<TableRows<T>>(`/db/${table}?${query(where, o)}`);

/** A table's rows (`where`: column = value), read again when the database changes; undefined `table`: nothing read. */
export function useRows<T = Record<string, unknown>>(table: string | undefined, where?: Record<string, string | number | undefined>, o: { search?: string; limit?: number; offset?: number } = {}) {
  const v = useVersion();
  const [data, setData] = useState<TableRows<T>>();
  const [error, setError] = useState<string>();
  const key = `${table}?${query(where, o)}`;
  const [local, setLocal] = useState(0);
  useEffect(() => {
    if (!table) return setData(undefined);
    let cancelled = false;
    readTable<T>(table, where, o).then((d) => !cancelled && (setData(d), setError(undefined)), (e) => !cancelled && setError(errorText(e)));
    return () => void (cancelled = true);
  }, [key, v, local]); // eslint-disable-line react-hooks/exhaustive-deps
  const reload = useCallback(() => setLocal((n) => n + 1), []);
  return { data, rows: data?.rows, error, loading: !!table && !data && !error, reload };
}

/** Changes, each as the user (their own elements only, checked like the assistant's); the reads follow. */
export const db = {
  insert: async (table: string, values: Record<string, unknown>) => {
    const r = await post<{ id?: number; text: string }>(`/db/${table}`, values);
    dbChanged();
    return r;
  },
  update: async (table: string, id: number | string, values: Record<string, unknown>) => {
    const r = await patch<{ text: string }>(`/db/${table}/${id}`, values);
    dbChanged();
    return r;
  },
  remove: async (table: string, id: number | string) => {
    const r = await del<{ text: string }>(`/db/${table}/${id}`);
    dbChanged();
    return r;
  },
};

/** The library's rows the screens use. */
export type ReportRow = { id: number; name: string; description: string | null; url: string | null; kind: "library" | "pbix"; detail: "definition" | "embed"; pbi_id: string | null; workspace_id: string | null; app_id: string | null; dataset_id: number | null; owner_id: number | null; public: number; error?: string | null; format?: string | null; folder?: string | null; folder_place?: "browser" | "server" | null };
export type DatasetRow = { id: number; name: string; description: string | null; url: string | null; pbi_id: string; workspace_id: string | null; app_id: string | null; owner_id: number | null; public: number };
export type ResourceRow = { id: number; name: string; description: string | null; url: string; folder_url: string | null; error: string | null; owner_id: number | null; public: number };

/** A report row as Power BI embeds it. */
export const embedRef = (r?: Pick<ReportRow, "pbi_id" | "workspace_id" | "app_id" | "name">) => (r?.pbi_id ? { id: r.pbi_id, groupId: r.workspace_id ?? undefined, appId: r.app_id ?? undefined, name: r.name } : undefined);
