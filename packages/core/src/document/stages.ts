import { officialContainerSlots } from "#/capabilities/shared/container-slots.ts";
import type {
  BundledFontFace,
  SystemFontQuery,
} from "#/kernel/font-environment.ts";
import { createResolver as createKernelResolver } from "#/kernel/resolve.ts";
import type { CapabilityModule } from "#/kernel/types.ts";

/** Creates a resolver with the selected capabilities and font resources supplied by its distribution. */
export function createResolver(
  modules: readonly CapabilityModule[],
  bundledFonts: readonly BundledFontFace[] = [],
  querySystemFonts?: SystemFontQuery,
) {
  return createKernelResolver(
    modules,
    officialContainerSlots,
    bundledFonts,
    querySystemFonts,
    async () => (await import("./node-placement.ts")).nodePlacementError,
  );
}

export * from "#/emit/index.ts";
export * from "#/import/index.ts";
export * from "#/codegen/index.ts";

/** Complete list of official capability names in canonical order. */
export const officialCapabilityNames = Object.freeze([
  "audio",
  "box",
  "chart",
  "comment",
  "footer-placeholder",
  "group",
  "image",
  "line",
  "masters",
  "motion",
  "notes",
  "placeholder",
  "shape",
  "slide-background",
  "table",
  "text",
  "transition",
  "video",
] as const);
