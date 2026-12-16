/**
 * Runs in the server's headless browser (bundled by gifs.ts): draws the app's mascot, then turns the SVG frames
 * taken by the server (its clock moved forward between them) into a transparent GIF.
 */
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { GIFEncoder, applyPalette, quantize } from "gifenc";
import { Mascot, type MascotState } from "@/features/mascot/mascot";
import type { Outfit } from "@/features/mascot/outfits";

const root = createRoot(document.getElementById("root")!);

Object.assign(window, {
  mascot(outfit: Outfit, state: MascotState, size: number) {
    flushSync(() => root.render(<Mascot outfit={outfit} state={state} size={size} />));
  },
  frame() {
    return new XMLSerializer().serializeToString(document.querySelector("#root svg")!);
  },
  async encode(frames: string[], size: number, delay: number) {
    const gif = GIFEncoder();
    const canvas = Object.assign(document.createElement("canvas"), { width: size, height: size });
    const ctx = canvas.getContext("2d", { willReadFrequently: true })!;
    const pictures = await Promise.all(
      frames.map(async (svg) => {
        const sized = svg.replace(/<svg([^>]*?)\swidth="[^"]*"/, "<svg$1").replace(/<svg([^>]*?)\sheight="[^"]*"/, "<svg$1").replace("<svg", `<svg width="${size}" height="${size}"`);
        const img = new Image();
        img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(sized)}`;
        await img.decode();
        return img;
      }),
    );
    for (const img of pictures) {
      ctx.clearRect(0, 0, size, size);
      const k = Math.min(size / img.width, size / img.height);
      ctx.drawImage(img, (size - img.width * k) / 2, (size - img.height * k) / 2, img.width * k, img.height * k);
      const { data } = ctx.getImageData(0, 0, size, size);
      // A GIF colour is transparent or not: the background goes, the edges stay a little jagged.
      const palette = quantize(data, 256, { format: "rgba4444", oneBitAlpha: true });
      const clear = palette.findIndex((c) => c[3] === 0);
      gif.writeFrame(applyPalette(data, palette, "rgba4444"), size, size, { palette, delay, transparent: clear >= 0, transparentIndex: Math.max(0, clear), dispose: 2 });
    }
    gif.finish();
    const bytes = gif.bytes();
    let binary = "";
    for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
    return btoa(binary);
  },
});
