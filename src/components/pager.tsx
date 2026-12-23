/** The pages of a long table (rows, or columns): "301–600 of 5 000" between its arrows. */
import { ChevronLeftIcon, ChevronRightIcon, ChevronsLeftIcon, ChevronsRightIcon } from "lucide-react";
import { Button } from "@/components/ui/button";

/** `at`: the first shown, from 1. Nothing is drawn when all fits in one page. */
export function Pager({ at, size, total, what, onChange, label }: { at: number; size: number; total: number; what: string; onChange: (at: number) => void; /** How a position is written (a column's letters). */ label?: (n: number) => string }) {
  if (total <= size) return null;
  const last = Math.floor((total - 1) / size) * size + 1;
  const say = label ?? ((n: number) => n.toLocaleString());
  const go = (to: number, name: string, icon: React.ReactNode, off: boolean) => <Button variant="ghost" size="icon-sm" disabled={off} title={name} aria-label={name} onClick={() => onChange(to)}>{icon}</Button>;
  return (
    <div className="flex items-center text-[12px] whitespace-nowrap text-muted-foreground tabular-nums">
      {go(1, `First ${what}`, <ChevronsLeftIcon />, at <= 1)}
      {go(Math.max(1, at - size), `Previous ${what}`, <ChevronLeftIcon />, at <= 1)}
      <span className="px-1.5">{what[0].toUpperCase() + what.slice(1)} {say(at)}–{say(Math.min(total, at + size - 1))} of {say(total)}</span>
      {go(at + size, `Next ${what}`, <ChevronRightIcon />, at >= last)}
      {go(last, `Last ${what}`, <ChevronsRightIcon />, at >= last)}
    </div>
  );
}
