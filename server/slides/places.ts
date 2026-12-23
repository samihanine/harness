/** The size of a picture, and where the grouped visuals of a report page are on it. */

/** The size of a PNG, JPEG or SVG. */
export function imageSize(b: Uint8Array): { w: number; h: number } | undefined {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (b[0] === 0x89 && b[1] === 0x50) return { w: v.getUint32(16), h: v.getUint32(20) };
  if (b[0] === 0xff && b[1] === 0xd8) {
    for (let i = 2; i + 9 < b.length; ) {
      if (b[i] !== 0xff) i++;
      else if (b[i + 1] >= 0xc0 && b[i + 1] <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(b[i + 1])) return { h: v.getUint16(i + 5), w: v.getUint16(i + 7) };
      else i += 2 + v.getUint16(i + 2);
    }
  }
  const head = new TextDecoder().decode(b.slice(0, 600));
  const box = head.match(/viewBox="[\d.\s-]*?([\d.]+)[\s,]+([\d.]+)"/);
  return box ? { w: Number(box[1]), h: Number(box[2]) } : undefined;
}

type Grouped = { name: string; x: number; y: number; group_name: string | null };
/** A visual's place on its page: a definition gives a grouped one its place within its group, the groups' own are added. */
export function onPage(v: Grouped, all: Grouped[]) {
  let { x, y } = v;
  for (let g = v.group_name, n = 0; g && n < 9; n++) {
    const group = all.find((o) => o.name === g);
    x += group?.x ?? 0;
    y += group?.y ?? 0;
    g = group?.group_name ?? null;
  }
  return { x, y };
}

type Placed = { name: string; x: number; y: number; w: number; h: number };
/** A visual as drawn (page pixels): its box, and the origin of what holds it (the page, or its group). */
export type DrawnVisual = { x: number; y: number; w: number; h: number; hx: number; hy: number };
const near = (a: number, b: number) => Math.abs(a - b) <= 4;

/**
 * The visuals matched to what is drawn, by size and place within what holds them. Those on the page itself first, and
 * each drawn one taken once: two groups can hold visuals alike (a row of slicers), read in the page's order.
 */
export function matchPlaces(visuals: Placed[], drawn: DrawnVisual[]) {
  const places: Record<string, { x: number; y: number }> = {};
  const taken = new Set<DrawnVisual>();
  const same = (v: Placed, d: DrawnVisual) => !taken.has(d) && near(d.w, v.w) && near(d.h, v.h);
  const take = (v: Placed, d?: DrawnVisual) => d && (taken.add(d), (places[v.name] = { x: Math.round(d.x), y: Math.round(d.y) }));
  // Certain first: held by the page, at the place given.
  for (const v of visuals) take(v, drawn.find((d) => same(v, d) && near(d.hx, 0) && near(d.hy, 0) && near(d.x, v.x) && near(d.y, v.y)));
  for (const v of visuals) if (!places[v.name]) take(v, drawn.find((d) => same(v, d) && near(d.x - d.hx, v.x) && near(d.y - d.hy, v.y)));
  return { moved: Object.fromEntries(visuals.filter((v) => places[v.name] && (!near(places[v.name].x, v.x) || !near(places[v.name].y, v.y))).map((v) => [v.name, places[v.name]])), missing: visuals.filter((v) => !places[v.name]).length };
}
