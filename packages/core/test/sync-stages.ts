import { officialContainerSlots } from "#/capabilities/shared/container-slots.ts";
import { documentCapabilities } from "#/document/all.ts";
import { createImporterSync } from "#/import/import.ts";
import { createResolverSync } from "#/kernel/resolve.ts";
import type { CapabilityModule } from "#/kernel/types.ts";

export { emitSync as emit } from "#/emit/emit.ts";
export { createImporterSync as createImporter };
export { createResolverSync as createKernelResolver };

export function createResolver(modules: readonly CapabilityModule[]) {
  return createResolverSync(modules, officialContainerSlots);
}

export const resolve = createResolver(documentCapabilities);
export const importPptx = createImporterSync(documentCapabilities);
