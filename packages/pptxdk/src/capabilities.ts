export {
  officialCapabilityNameSchema,
  officialCapabilityNames,
  selectCapabilities,
  type OfficialCapabilityName,
} from "./select-capabilities.ts";
export { createCodegen, createImporter } from "@pptxdk/core/stages";
export { createResolver } from "./bundled-fonts.ts";
export type { CapabilityModule } from "@pptxdk/core/kernel";
