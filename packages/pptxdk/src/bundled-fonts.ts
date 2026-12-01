import { readFile } from "node:fs/promises";

import {
  createSealedFontFace,
  type CapabilityModule,
  type FontFace,
} from "@pptxdk/core/kernel";
import { createResolver as createCoreResolver } from "@pptxdk/core/stages";

const noto = (["Regular", "Bold"] as const).map((name) => {
  const weight = name === "Regular" ? 400 : 700;
  const style = "normal" as const;
  let pending: Promise<FontFace> | undefined;
  return {
    family: "Noto Sans SC",
    weight,
    style,
    load() {
      // The shared immutable resource can serve concurrent, independently cancellable resolutions.
      return (pending ??= readFile(
        new URL(import.meta.resolve(`#fonts/NotoSansSC-${name}.ttf`)),
      )
        .then((bytes) => createSealedFontFace({ weight, style, bytes }))
        .catch((error: unknown) => {
          pending = undefined;
          throw error;
        }));
    },
  };
});

/** Creates a reusable resolver bound to the selected official and custom modules with the standard SDK's offline fonts. */
export function createResolver(modules: readonly CapabilityModule[]) {
  return createCoreResolver(modules, noto, async (face, signal) =>
    (await import("./system-fonts.ts")).querySystemFonts(face, signal),
  );
}
