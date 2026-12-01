import { officialContainerSlots } from "#/capabilities/shared/container-slots.ts";
import { createResolver as createKernelResolver } from "#/kernel/resolve.ts";
import type { CapabilityModule } from "#/kernel/types.ts";

/** Creates a reusable resolver bound to the selected official and custom modules. */
export function createResolver(modules: readonly CapabilityModule[]) {
  return createKernelResolver(modules, officialContainerSlots);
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
