import {
  buildOptionsShape as coreBuildOptionsShape,
  resolveOptionsShape as coreResolveOptionsShape,
  type BuildOptions as CoreBuildOptions,
  type ResolveOptions as CoreResolveOptions,
} from "@pptxdk/core/kernel";
import type { PreviewOptions as CorePreviewOptions } from "@pptxdk/preview";
import { z } from "zod";

import {
  capabilitiesSelectionSchema,
  type OfficialCapabilityName,
} from "./select-capabilities.ts";

type CapabilitySelection = {
  /** Load and allow only these official capabilities. Omit or pass undefined for all, or [] for none. Duplicate names are used once in first-seen order. */
  readonly capabilities?: readonly OfficialCapabilityName[] | undefined;
};
export type ResolveOptions = CoreResolveOptions & CapabilitySelection;
export type BuildOptions = CoreBuildOptions & CapabilitySelection;
export type PreviewOptions = CorePreviewOptions & CapabilitySelection;
export const resolveOptionsShape = {
  ...coreResolveOptionsShape,
  capabilities: capabilitiesSelectionSchema.optional(),
};
export const buildOptionsShape = {
  ...coreBuildOptionsShape,
  capabilities: resolveOptionsShape.capabilities,
};
export const resolveOptionsSchema: z.ZodType<ResolveOptions> = z
  .strictObject(resolveOptionsShape)
  .readonly();
export const buildOptionsSchema: z.ZodType<BuildOptions> = z
  .strictObject(buildOptionsShape)
  .readonly();
