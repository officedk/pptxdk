export {
  officialCapabilityNameSchema,
  officialCapabilityNames,
  selectCapabilities,
  type OfficialCapabilityName,
} from "./select-capabilities.ts";

export {
  createCodegen,
  createImporter,
  createResolver,
} from "@pptxdk/core/stages";
import type { documentCapabilities } from "@pptxdk/core";

export type {
  CapabilityModule,
  NativeMechanismDefinition,
} from "@pptxdk/core/kernel";

/**
 * Static type of the tuple returned by selecting every official capability in order.
 * Lets compile-time exhaustive mechanism mappings stay keyed by literal mechanism names
 * while runtime callers assemble the same modules through `selectCapabilities`.
 */
export type OfficialCapabilityModules = typeof documentCapabilities;
