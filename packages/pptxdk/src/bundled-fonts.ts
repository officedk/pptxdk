import { readFile } from "node:fs/promises";

import {
  createSealedFontFace,
  normalizeFontFamily,
  type FontFace,
  type FontProvider,
} from "@pptxdk/core/kernel";

const notoWeights = new Map<400 | 700, Promise<FontFace>>();

function loadNotoFace(weight: 400 | 700): Promise<FontFace> {
  const cached = notoWeights.get(weight);
  if (cached !== undefined) return cached;
  const name = weight === 400 ? "Regular" : "Bold";
  const pending = readFile(
    new URL(import.meta.resolve(`#fonts/NotoSansSC-${name}.ttf`)),
  )
    // Shared immutable font faces safely serve concurrent resolvers; clear the entry if reading fails.
    .then((bytes) => createSealedFontFace({ weight, style: "normal", bytes }))
    .catch((error: unknown) => {
      notoWeights.delete(weight);
      throw error;
    });
  notoWeights.set(weight, pending);
  return pending;
}

/**
 * Default offline font provider serving the bundled `Noto Sans SC` Regular (400)
 * and Bold (700) faces lazily on demand.
 */
export const bundledFonts: FontProvider = async (descriptor, signal) => {
  signal?.throwIfAborted();
  if (
    normalizeFontFamily(descriptor.family).toLowerCase() !== "noto sans sc" ||
    descriptor.style !== "normal" ||
    (descriptor.weight !== 400 && descriptor.weight !== 700)
  ) {
    return undefined;
  }
  const load = loadNotoFace(descriptor.weight);
  if (signal === undefined) {
    return [await load];
  }
  const face = await new Promise<FontFace>((resolve, reject) => {
    const onAbort = () => reject(signal.reason);
    signal.addEventListener("abort", onAbort, { once: true });
    load.then(
      (resolved) => {
        signal.removeEventListener("abort", onAbort);
        resolve(resolved);
      },
      (error: unknown) => {
        signal.removeEventListener("abort", onAbort);
        reject(error);
      },
    );
  });
  signal.throwIfAborted();
  return [face];
};
