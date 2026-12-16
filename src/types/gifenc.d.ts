declare module "gifenc" {
  export function GIFEncoder(): { writeFrame(index: Uint8Array, w: number, h: number, o?: { palette?: number[][]; delay?: number; transparent?: boolean; transparentIndex?: number; dispose?: number }): void; finish(): void; bytes(): Uint8Array };
  export function quantize(data: Uint8ClampedArray, colors: number, o?: { format?: "rgb565" | "rgb444" | "rgba4444"; oneBitAlpha?: boolean | number }): number[][];
  export function applyPalette(data: Uint8ClampedArray, palette: number[][], format?: "rgb565" | "rgb444" | "rgba4444"): Uint8Array;
}
