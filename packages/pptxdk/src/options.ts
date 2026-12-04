import {
  BuildError,
  buildOptionsShape as coreBuildOptionsShape,
  invalidResolveOptionsError,
  previewPagesSchema,
  toBuildDiagnostic,
  resolveOptionsShape as coreResolveOptionsShape,
  type BuildOptions as CoreBuildOptions,
  type ResolveOptions as CoreResolveOptions,
} from "@pptxdk/core/kernel";
import { validateOptions } from "@pptxdk/core/stages";
import type { PreviewOptions as CorePreviewOptions } from "@pptxdk/preview";
import { z } from "zod";

import {
  capabilitiesSelectionSchema,
  validateCapabilityNames,
  type OfficialCapabilityName,
} from "./select-capabilities.ts";

type CapabilitySelection = {
  /** Load and allow only these official capabilities. Omit or pass undefined for all, or [] for none. Duplicate names are used once in first-seen order. */
  readonly capabilities?: readonly OfficialCapabilityName[] | undefined;
};
export type ResolveOptions = CoreResolveOptions & CapabilitySelection;
export type BuildOptions = CoreBuildOptions & CapabilitySelection;
export type PreviewOptions = CorePreviewOptions & CapabilitySelection;
export const previewDpiSchema = z.number().positive();
export const resolveOptionsShape = {
  ...coreResolveOptionsShape,
  capabilities: capabilitiesSelectionSchema.optional(),
};
export const buildOptionsShape = {
  ...coreBuildOptionsShape,
  capabilities: resolveOptionsShape.capabilities,
};
export const previewOptionsShape = {
  ...resolveOptionsShape,
  pages: previewPagesSchema.optional(),
};
export const resolveOptionsSchema: z.ZodType<ResolveOptions> = z
  .strictObject(resolveOptionsShape)
  .readonly();
export const buildOptionsSchema: z.ZodType<BuildOptions> = z
  .strictObject(buildOptionsShape)
  .readonly();
export const previewOptionsSchema: z.ZodType<PreviewOptions> = z
  .strictObject(previewOptionsShape)
  .readonly();

export function isOptionRecord(
  value: unknown,
): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/**
 * Throws a structured `BuildError` for invalid `BuildOptions` (including `capabilities`
 * and prototype/unknown keys) without dropping non-enumerable or inherited properties.
 */
export function throwBuildOptionsError(
  options: Record<string, unknown>,
  error: z.ZodError,
): never {
  const issue = error.issues[0];
  if (issue?.code === "unrecognized_keys" && issue.path.length === 0) {
    const key = String(issue.keys[0] ?? "unknown");
    throw new BuildError([
      toBuildDiagnostic(
        "build",
        "unknown-parameter",
        `Build options contain unknown parameter ${key}`,
        { prop: key, scope: "options" },
      ),
    ]);
  }
  const field = issue?.path[0];
  if (field === "capabilities") {
    validateCapabilityNames(options["capabilities"]);
  }
  const coreOptions: Record<string, unknown> = {};
  for (const key of Object.keys(coreBuildOptionsShape)) {
    if (key in options) {
      coreOptions[key] = options[key];
    }
  }
  validateOptions(coreOptions as CoreBuildOptions);
  throw new BuildError([
    toBuildDiagnostic(
      typeof field === "string" ? `build.${field}` : "build",
      "invalid-options",
      issue?.message ?? "Build options are invalid",
      typeof field === "string" ? { field } : undefined,
    ),
  ]);
}

/**
 * Validates and normalizes cross-platform `ResolveOptions`, handling `capabilities`
 * diagnostics and prototype/unknown keys uniformly.
 */
export function parseCoreResolveOptions(
  options: ResolveOptions,
): ResolveOptions {
  if (!isOptionRecord(options)) {
    throw invalidResolveOptionsError(
      resolveOptionsSchema.safeParse(options).error!,
    );
  }
  const parsed = resolveOptionsSchema.safeParse(options);
  if (!parsed.success) {
    if (parsed.error.issues[0]?.path[0] === "capabilities") {
      validateCapabilityNames(options["capabilities"]);
    }
    throw invalidResolveOptionsError(parsed.error);
  }
  return parsed.data;
}

/**
 * Validates and normalizes cross-platform `BuildOptions`, handling `capabilities`,
 * target/embedFonts, and prototype/unknown keys uniformly.
 */
export function parseCoreBuildOptions(options: BuildOptions): BuildOptions {
  if (!isOptionRecord(options)) {
    validateOptions(options as CoreBuildOptions);
    throw new BuildError([
      toBuildDiagnostic(
        "build",
        "invalid-options",
        "Build options must be an object",
      ),
    ]);
  }
  const parsed = buildOptionsSchema.safeParse(options);
  if (!parsed.success) {
    throwBuildOptionsError(options, parsed.error);
  }
  return parsed.data;
}
