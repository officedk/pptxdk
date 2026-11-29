import type { ReactNode } from "react";

import { documentCapabilities } from "#/document/all.ts";
import { createResolver } from "#/document/stages.ts";
import { emit, emittedBuildQuery, validateOptions } from "#/emit/index.ts";
import type {
  BuildOptions,
  BuildResult,
  Resolution,
  ResolveOptions,
} from "#/kernel/build.ts";
import { CommonNode } from "#/kernel/document.ts";

import {
  paint,
  validatePaintOptions,
  type PreviewOptions,
  type PreviewResult,
} from "./adapters.ts";
import { expandDocument } from "./adapters.ts";
import { resolve as resolveSync } from "./sync-stages.ts";

const resolveDefault = createResolver(documentCapabilities);

/**
 * Synchronously resolves an editable CommonNode document with the default capability set.
 */
export function resolve(
  document: CommonNode,
  options: ResolveOptions = {},
): Resolution {
  return resolveSync(document, options);
}

/**
 * Stage-composed build helper for capability tests across both JSX and CommonNode entries.
 */
export async function build(
  input: ReactNode | CommonNode,
  options: BuildOptions = {},
): Promise<BuildResult> {
  validateOptions(options);
  const resolveOptions: ResolveOptions =
    options.signal === undefined ? {} : { signal: options.signal };
  const document =
    input instanceof CommonNode
      ? input
      : await expandDocument(
          input,
          options.signal === undefined ? {} : { signal: options.signal },
        );
  const resolution = await resolveDefault(document, resolveOptions);
  const emitted = await emit(resolution, options);
  const query = emittedBuildQuery(emitted.report, resolution);
  return Object.freeze({
    pptx: emitted.pptx,
    report: emitted.report,
    slides: query.slides,
    slide: (id: string) => query.slide(id),
  });
}

export async function buildDocument(
  document: CommonNode,
  options: BuildOptions = {},
): Promise<BuildResult> {
  return build(document, options);
}

/**
 * Stage-composed static preview helper for capability tests across both JSX and CommonNode entries.
 */
export async function preview(
  input: ReactNode | CommonNode,
  options: PreviewOptions = {},
): Promise<PreviewResult> {
  const validatedOptions = validatePaintOptions(options);
  if (validatedOptions.signal?.aborted) throw validatedOptions.signal.reason;
  const signalOption =
    validatedOptions.signal === undefined
      ? {}
      : { signal: validatedOptions.signal };
  const document =
    input instanceof CommonNode
      ? input
      : await expandDocument(input, signalOption);
  const resolution = await resolveDefault(document, signalOption);
  const { pages } = await paint(resolution, validatedOptions);
  return Object.freeze({
    report: resolution.report,
    slides: resolution.slides,
    slide: (id: string) => resolution.slide(id),
    pages,
  });
}
