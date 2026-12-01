import type { FontStyleDescriptor } from "@pptxdk/core/kernel";

/** Platform adapters return exact static SFNT bytes, including the selected member of a collection. */
export function querySystemFonts(
  _face: FontStyleDescriptor,
  _signal?: AbortSignal,
): Promise<readonly Uint8Array[]> {
  throw new Error(`System font lookup is unavailable on ${process.platform}`);
}
