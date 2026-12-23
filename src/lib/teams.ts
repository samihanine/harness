/** The Teams chats linked to the user's projects, as the sidebar lists them. */
import { useEffect, useState, useSyncExternalStore } from "react";
import type { LinkedChat } from "@shared/messenger";
import { get } from "./api";
import { useProjectsVersion } from "./projects";

let version = 0;
const listeners = new Set<() => void>();
/** A chat linked, removed, turned on or off here. */
export const teamsChanged = () => (version++, listeners.forEach((l) => l()));

export function useLinkedChats() {
  const projects = useProjectsVersion();
  const v = useSyncExternalStore((l) => (listeners.add(l), () => void listeners.delete(l)), () => version);
  const [list, setList] = useState<LinkedChat[]>([]);
  useEffect(() => {
    let gone = false;
    const read = () => !document.hidden && void get<LinkedChat[]>("/teams/chats").then((l) => !gone && setList((was) => (JSON.stringify(was) === JSON.stringify(l) ? was : l)), () => undefined);
    read();
    const t = setInterval(read, 10_000);
    return () => ((gone = true), clearInterval(t));
  }, [projects, v]);
  return list;
}
