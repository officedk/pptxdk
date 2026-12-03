import { encodeRgbaPng } from "#/kernel/capability.ts";

export { encodeRgbaPng };

/** Renders an opaque default poster without external assets or a native codec. */
export function renderMediaPoster(
  width: number,
  height: number,
  pixel: (x: number, y: number) => readonly [number, number, number],
): Uint8Array {
  const pixels = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      pixels.set([...pixel(x, y), 255], (y * width + x) * 4);
    }
  }
  return encodeRgbaPng(width, height, pixels);
}
