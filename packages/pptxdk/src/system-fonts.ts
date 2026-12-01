import type { FontStyleDescriptor } from "@pptxdk/core/kernel";

/** Platform adapters return exact static SFNT bytes, including the selected member of a collection. */
export async function querySystemFonts(
  face: FontStyleDescriptor,
  signal?: AbortSignal,
): Promise<readonly Uint8Array[]> {
  if (process.platform === "win32") {
    const { queryWindowsFonts } = await import("./system-fonts/windows.ts");
    return queryWindowsFonts(face, signal);
  }
  if (process.platform === "linux") {
    const { queryLinuxFonts } = await import("./system-fonts/linux.ts");
    return queryLinuxFonts(face, signal);
  }
  throw new Error(`System font lookup is unavailable on ${process.platform}`);
}
