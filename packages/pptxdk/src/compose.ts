import {
  CommonNode,
  captureDeclaration,
  isCapturedDeclaration,
  validateResolveOptions,
  type BuildOptions as CoreBuildOptions,
  type BuildResult,
  type DeclarationContainer,
  type Resolution,
} from "@pptxdk/core/kernel";
import { emit, emittedBuildQuery, validateOptions } from "@pptxdk/core/stages";
import type { ReactNode } from "react";

import { createResolver } from "./bundled-fonts.ts";
import { type BuildOptions, type ResolveOptions } from "./options.ts";
import {
  officialCapabilityNames,
  selectCapabilities,
} from "./select-capabilities.ts";

export function throwIfInvalidReferenceDateOption(
  issueField: PropertyKey | undefined,
  options: { readonly referenceDate?: unknown },
): void {
  if (issueField === "referenceDate") {
    validateResolveOptions({
      referenceDate: options.referenceDate as ResolveOptions["referenceDate"],
    });
  }
}

export function prepareDocumentInput(
  input: ReactNode | CommonNode,
): ReactNode | DeclarationContainer {
  return input instanceof CommonNode ? captureDeclaration(input) : input;
}

/** Resolves a captured document or expands JSX with the lazily loaded React adapter. */
export async function resolveDocumentInput(
  input: ReactNode | CommonNode | DeclarationContainer,
  options: ResolveOptions = {},
): Promise<Resolution> {
  if (options === null || typeof options !== "object" || Array.isArray(options))
    validateResolveOptions(options);
  const { capabilities = officialCapabilityNames, ...coreOptions } = options;
  validateResolveOptions(coreOptions);
  coreOptions.signal?.throwIfAborted();
  const captured =
    input instanceof CommonNode ? captureDeclaration(input) : input;
  const modules = await selectCapabilities(capabilities, {
    signal: coreOptions.signal,
  });
  const resolveDeclaration = createResolver(modules);
  if (isCapturedDeclaration(captured)) {
    return resolveDeclaration(captured, coreOptions);
  }
  const { expandDocument } = await import("@pptxdk/react");
  options.signal?.throwIfAborted();
  const document = await expandDocument(captured, coreOptions);
  return resolveDeclaration(document, coreOptions);
}

/** Emits a PPTX archive and BuildResult from an immutable Resolution snapshot. */
export async function emitBuildResult(
  resolution: Resolution,
  options: CoreBuildOptions = {},
): Promise<BuildResult> {
  const {
    referenceDate: _referenceDate,
    useSystemFonts: _systemFonts,
    ...emitOptions
  } = options;
  const emitted = await emit(resolution, emitOptions);
  const query = emittedBuildQuery(emitted.report, resolution);
  return Object.freeze({
    pptx: emitted.pptx,
    report: emitted.report,
    slides: query.slides,
    slide: (id: string) => query.slide(id),
  });
}

/** Resolve with all official capabilities by default, or only the modules named in options. */
export function resolve(
  input: ReactNode | CommonNode,
  options: ResolveOptions = {},
): Promise<Resolution> {
  return resolveDocumentInput(input, options);
}

/** Resolve and emit with all official capabilities by default, or only the modules named in options. */
export async function build(
  input: ReactNode | CommonNode,
  options: BuildOptions = {},
): Promise<BuildResult> {
  if (options === null || typeof options !== "object" || Array.isArray(options))
    validateOptions(options);
  const { capabilities, ...coreOptions } = options;
  validateOptions(coreOptions);
  const { referenceDate, useSystemFonts, signal } = coreOptions;
  const resolution = await resolve(input, {
    capabilities,
    useSystemFonts,
    referenceDate,
    signal,
  });
  return emitBuildResult(resolution, coreOptions);
}
