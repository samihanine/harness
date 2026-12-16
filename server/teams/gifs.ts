/**
 * The Messenger's mascot GIFs, made when first asked for (not all at start: outfits and animations keep being
 * added) and kept in .local/gifs/<version>, the version being a hash of the mascot's drawing: a changed drawing
 * makes new GIFs. Drawn by the server's headless browser on a fake clock: each frame is the animation moved
 * forward exactly one step, so a GIF takes about a second and never comes out frozen (a hidden browser tab
 * pauses its animations: the old GIFs drawn in the app were sometimes still pictures).
 */
import { mkdir, readdir, rename, rm } from "node:fs/promises";
import { join } from "node:path";
import { DATA_DIR } from "../settings";
import { sharedBrowser } from "../capture/browser";
import { GIF_KEYS } from "./moods";

const ROOT = join(DATA_DIR, "gifs");
const SOURCES = ["src/features/mascot/mascot.tsx", "src/features/mascot/outfits.tsx", "server/teams/gif-page.tsx"].map((p) => join(import.meta.dir, "..", "..", p));
const SIZE = 180;
const FPS = 12;
const SECONDS = 2.4;

let version: Promise<string> | undefined;
const dir = () =>
  (version ??= (async () => {
    const hash = new Bun.CryptoHasher("sha1");
    for (const file of SOURCES) hash.update(await Bun.file(file).arrayBuffer());
    hash.update(`${SIZE}/${FPS}/${SECONDS}`);
    const v = hash.digest("hex").slice(0, 12);
    // GIFs of an older drawing (and the old flat folder) are no longer used.
    for (const entry of await readdir(ROOT, { withFileTypes: true }).catch(() => [])) if (entry.name !== v) await rm(join(ROOT, entry.name), { recursive: true, force: true }).catch(() => undefined);
    return join(ROOT, v);
  })());

let script: Promise<string> | undefined;
const bundle = () =>
  (script ??= (async () => {
    const out = await Bun.build({ entrypoints: [join(import.meta.dir, "gif-page.tsx")], target: "browser", minify: true, define: { "process.env.NODE_ENV": '"production"' } });
    if (!out.success) throw new Error(`The mascot could not be bundled: ${out.logs.map(String).join("; ")}`);
    return out.outputs[0].text();
  })().catch((e) => {
    script = undefined;
    throw e;
  }));

/** A GIF is complete when it ends with the GIF trailer: a file cut short is made again. */
const complete = (b: Uint8Array) => b.length > 2000 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46 && b[b.length - 1] === 0x3b;

async function draw(key: string) {
  const [outfit, state] = [key.slice(0, key.indexOf("-")), key.slice(key.indexOf("-") + 1)];
  const [browser, js] = await Promise.all([sharedBrowser(), bundle()]);
  const context = await browser.newContext({ viewport: { width: 400, height: 400 } });
  try {
    await context.clock.install({ time: 0 });
    const page = await context.newPage();
    await page.setContent(`<!doctype html><html><body style="margin:0;background:transparent"><div id="root"></div><script>${js.replace(/<\/script/gi, "<\\/script")}</script></body></html>`);
    await page.evaluate(([o, s, size]) => (window as never as { mascot(o: string, s: string, n: number): void }).mascot(o, s, size), [outfit, state, SIZE] as const);
    // Settled into its loop first (a pose moves to its place in half a second).
    await page.clock.runFor(1000);
    const frames: string[] = [];
    for (let i = 0; i < Math.round(SECONDS * FPS); i++) {
      frames.push(await page.evaluate(() => (window as never as { frame(): string }).frame()));
      await page.clock.runFor(1000 / FPS);
    }
    const base64 = await page.evaluate(([f, size, delay]) => (window as never as { encode(f: string[], n: number, d: number): Promise<string> }).encode(f, size, delay), [frames, SIZE, 1000 / FPS] as const);
    return new Uint8Array(Buffer.from(base64, "base64"));
  } finally {
    await context.close().catch(() => undefined);
  }
}

const making = new Map<string, Promise<Uint8Array>>();

/** The GIF of an outfit and expression ("diver-happy"): from the cache, or drawn now (concurrent asks share one drawing). */
export function mascotGif(key: string): Promise<Uint8Array> {
  if (!GIF_KEYS.includes(key)) return Promise.reject(new Error(`Unknown GIF "${key}"`));
  let job = making.get(key);
  if (!job) {
    job = (async () => {
      const folder = await dir();
      const file = Bun.file(join(folder, `${key}.gif`));
      if (await file.exists()) {
        const cached = new Uint8Array(await file.arrayBuffer());
        if (complete(cached)) return cached;
      }
      const gif = await draw(key);
      if (!complete(gif)) throw new Error(`The GIF "${key}" came out incomplete.`);
      await mkdir(folder, { recursive: true });
      const temp = join(folder, `${key}.${crypto.randomUUID()}.tmp`);
      await Bun.write(temp, gif);
      await rename(temp, join(folder, `${key}.gif`));
      return gif;
    })().finally(() => making.delete(key));
    making.set(key, job);
  }
  return job;
}
