/**
 * What the Teams assistant can send: a GIF of the mascot in an outfit (the app's: src/features/mascot/outfits) and an expression
 * (its states). Read from the mascot itself: a new outfit or animation is available at once, its GIF drawn when first asked for.
 */
import { OUTFIT_LABELS, OUTFITS as DRAWN, STATES, type Outfit } from "@/features/mascot";

const NAMES: Partial<Record<Outfit, string>> = { diver: "diving suit (default)" };
export const OUTFIT_NAMES = Object.fromEntries((Object.keys(DRAWN) as Outfit[]).map((o) => [o, NAMES[o] ?? OUTFIT_LABELS[o].toLowerCase()])) as Record<Outfit, string>;
export const OUTFITS = Object.keys(DRAWN) as [Outfit, ...Outfit[]];
export const EXPRESSIONS = [...STATES] as [string, ...string[]];
export const gifKey = (outfit: string, expression: string) => `${outfit}-${expression}`;
export const GIF_KEYS = OUTFITS.flatMap((o) => EXPRESSIONS.map((e) => gifKey(o, e)));
