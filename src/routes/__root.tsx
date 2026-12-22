/// <reference types="vite/client" />
import { useEffect, useState } from "react";
import { Outlet, createRootRoute, useLocation } from "@tanstack/react-router";
import { Toaster } from "@/components/ui/sonner";
import { TooltipProvider } from "@/components/ui/tooltip";
import { Sidebar } from "@/features/projects/sidebar";
import { get } from "@/lib/api";
import { useSettings } from "@/lib/settings";
import { applyTheme } from "@/lib/theme";
import "@/styles.css";

export const Route = createRootRoute({ component: Layout });

/** Black or white text on a color. */
export function readableOn(color: string) {
  const m = color.match(/^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i);
  if (!m) return "#ffffff";
  const [r, g, b] = m.slice(1).map((h) => parseInt(h, 16) / 255);
  return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.6 ? "#111111" : "#ffffff";
}

function Layout() {
  const settings = useSettings();
  const path = useLocation({ select: (l) => l.pathname });
  const [signedIn, setSignedIn] = useState<boolean>();
  useEffect(() => applyTheme(), []);
  useEffect(() => void get("/auth").then((s) => setSignedIn(s.signedIn), () => setSignedIn(false)), [path]);
  const primary = settings?.general.primaryColor ?? "#b39251";
  const style = { "--primary": primary, "--color-primary": primary, "--ring": primary, "--color-ring": primary, "--primary-foreground": readableOn(primary), "--color-primary-foreground": readableOn(primary) } as React.CSSProperties;
  // Pages made to be framed elsewhere (/iframe/…): nothing of the app around them.
  if (path.startsWith("/iframe/")) return <Outlet />;
  return (
    <TooltipProvider delayDuration={300}>
      <div style={style} className="flex h-screen overflow-hidden bg-background">
        <Sidebar signedIn={signedIn} />
        <main className="relative isolate min-w-0 flex-1 bg-card">
          <Outlet />
        </main>
        <Toaster position="bottom-right" />
      </div>
    </TooltipProvider>
  );
}
