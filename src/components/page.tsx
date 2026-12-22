/** A page beside the chat (Library, Settings): its title, its tabs as pills, its actions, its content. */
import type { ReactNode } from "react";
import { Pills } from "./common";
import { cn } from "@/lib/utils";

export type Tab<T extends string> = { id: T; label: string; icon?: ReactNode; count?: number };

export function Page<T extends string>(o: { title: string; actions?: ReactNode; tabs: Tab<T>[]; tab: T; onTab: (t: T) => void; children: ReactNode; /** Content scrolls (false: the tab fills the page). */ scroll?: boolean }) {
  return (
    <div className="flex h-full min-w-0 flex-col">
      <header className="flex min-h-14 flex-wrap items-center gap-x-3 gap-y-1 border-b px-5 py-2">
        <h1 className="flex-1 text-[15px] font-semibold tracking-tight">{o.title}</h1>
        <div className="flex shrink-0 flex-wrap items-center gap-2">{o.actions}</div>
      </header>
      <div className="border-b px-5 py-2"><Pills value={o.tab} onChange={o.onTab} options={o.tabs} /></div>
      <div className={cn("min-h-0 flex-1", o.scroll === false ? "flex flex-col" : "overflow-auto")}>{o.children}</div>
    </div>
  );
}
