import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import {
  createSealedFontFace,
  markSealedFont,
  type CapabilityModule,
  type FontFace,
} from "@pptxdk/core/kernel";
import { createResolver as createCoreResolver } from "@pptxdk/core/stages";

let faces: readonly FontFace[] | undefined;
const noto = markSealedFont({
  family: "Noto Sans SC",
  // Keep package imports, font-name references, and blank decks free of font I/O.
  get faces() {
    return (faces ??= Object.freeze(
      (["Regular", "Bold"] as const).map((style) =>
        createSealedFontFace({
          weight: style === "Regular" ? 400 : 700,
          style: "normal",
          bytes: readFileSync(
            fileURLToPath(
              import.meta.resolve(`#fonts/NotoSansSC-${style}.ttf`),
            ),
          ),
        }),
      ),
    ));
  },
});

/** Creates a reusable resolver bound to the selected official and custom modules with the standard SDK's offline fonts. */
export function createResolver(modules: readonly CapabilityModule[]) {
  return createCoreResolver(modules, [noto], async (face, signal) =>
    (await import("./system-fonts.ts")).querySystemFonts(face, signal),
  );
}
