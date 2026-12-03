import type { FontProvider, FontStyleDescriptor } from "@pptxdk/core/kernel";

/** Adapters return matching static faces or variable sources as single-face SFNTs. */
async function querySystemFonts(
  face: FontStyleDescriptor,
  signal?: AbortSignal,
): Promise<readonly Uint8Array[]> {
  signal?.throwIfAborted();
  if (process.platform === "win32") {
    const { queryWindowsFonts } = await import("./system-fonts/windows.ts");
    return queryWindowsFonts(face, signal);
  }
  if (process.platform === "linux") {
    const { queryLinuxFonts } = await import("./system-fonts/linux.ts");
    return queryLinuxFonts(face, signal);
  }
  if (process.platform === "darwin") {
    const { queryMacSystemFonts } = await import("./system-fonts/macos.ts");
    return queryMacSystemFonts(face, signal);
  }
  throw new Error(`System font lookup is unavailable on ${process.platform}`);
}

/**
 * Node.js `FontProvider` querying exact installed OS font faces lazily on demand
 * via Linux Fontconfig, Windows DirectWrite, and macOS Core Text.
 */
export const systemFonts: FontProvider = querySystemFonts;
