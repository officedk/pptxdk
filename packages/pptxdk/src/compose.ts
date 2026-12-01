import {
  CommonNode,
  captureDeclaration,
  isCapturedDeclaration,
  validateResolveOptions,
  type BuildOptions,
  type BuildResult,
  type DeclarationContainer,
  type Resolution,
  type ResolveOptions,
} from "@pptxdk/core/kernel";
import { emit, emittedBuildQuery, validateOptions } from "@pptxdk/core/stages";
import type { ReactNode } from "react";

type ResolveDeclaration = (
  document: DeclarationContainer,
  options?: ResolveOptions,
) => Promise<Resolution>;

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
  resolveDeclaration: ResolveDeclaration,
  input: ReactNode | CommonNode | DeclarationContainer,
  options: ResolveOptions = {},
): Promise<Resolution> {
  validateResolveOptions(options);
  options.signal?.throwIfAborted();
  if (input instanceof CommonNode || isCapturedDeclaration(input)) {
    return resolveDeclaration(input, options);
  }
  const { expandDocument } = await import("@pptxdk/react");
  options.signal?.throwIfAborted();
  const document = await expandDocument(input, options);
  return resolveDeclaration(document, options);
}

/** Emits a PPTX archive and BuildResult from an immutable Resolution snapshot. */
export async function emitBuildResult(
  resolution: Resolution,
  options: BuildOptions = {},
): Promise<BuildResult> {
  const {
    referenceDate: _referenceDate,
    useSystemFonts: _useSystemFonts,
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

export function createStagePipeline(resolveDeclaration: ResolveDeclaration) {
  function resolve(
    input: ReactNode | CommonNode,
    options: ResolveOptions = {},
  ): Promise<Resolution> {
    return resolveDocumentInput(resolveDeclaration, input, options);
  }

  async function build(
    input: ReactNode | CommonNode,
    options: BuildOptions = {},
  ): Promise<BuildResult> {
    validateOptions(options);
    const { referenceDate, useSystemFonts, signal } = options;
    const resolveOptions: ResolveOptions = {
      referenceDate,
      useSystemFonts,
      signal,
    };
    const resolution = await resolve(input, resolveOptions);
    return emitBuildResult(resolution, options);
  }

  return { resolve, build };
}
