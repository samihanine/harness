/**
 * The files open next to a conversation: a tab is a file (or a report folder) of the conversation's folder, opened by
 * the user or the assistant. Kept with the conversation (conversation.tabs), sent with each message.
 */
export type FileTab = { path: string; /** An Excel file's sheet. */ sheet?: string };
export type Viewer = { tabs: FileTab[]; active?: string };

export const emptyViewer: Viewer = { tabs: [] };

export function openTab(v: Viewer, tab: FileTab): Viewer {
  const had = v.tabs.some((t) => t.path === tab.path);
  return { tabs: had ? v.tabs.map((t) => (t.path === tab.path ? { ...t, ...tab } : t)) : [...v.tabs, tab], active: tab.path };
}

export function closeTab(v: Viewer, path: string): Viewer {
  const i = v.tabs.findIndex((t) => t.path === path);
  if (i < 0) return v;
  const tabs = v.tabs.filter((t) => t.path !== path);
  return { tabs, active: v.active === path ? (tabs[Math.min(i, tabs.length - 1)]?.path) : v.active };
}

/** Tabs that follow a renamed or moved file (or folder). */
export const movedTabs = (v: Viewer, from: string, to: string): Viewer => {
  const move = (p: string) => (p === from ? to : p.startsWith(`${from}/`) ? to + p.slice(from.length) : p);
  // Never two tabs of the same file.
  const tabs = v.tabs.map((t) => ({ ...t, path: move(t.path) }));
  return { tabs: tabs.filter((t, i) => tabs.findIndex((x) => x.path === t.path) === i), active: v.active && move(v.active) };
};
