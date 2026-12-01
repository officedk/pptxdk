import { documentCapabilities } from "@pptxdk/core";
import type { DeclarationContainer, CommonNode } from "@pptxdk/core/kernel";
import {
  paint,
  validatePaintOptions,
  type PreviewOptions,
  type PreviewResult,
} from "@pptxdk/preview";
import type { ReactNode } from "react";

import { createResolver } from "./bundled-fonts.ts";
import { resolveDocumentInput } from "./compose.ts";

const resolveDocument = createResolver(documentCapabilities);

export async function runPreview(
  input: ReactNode | CommonNode | DeclarationContainer,
  options: PreviewOptions = {},
): Promise<PreviewResult> {
  if (
    typeof options !== "object" ||
    options === null ||
    Array.isArray(options)
  ) {
    validatePaintOptions(options);
  }
  const { referenceDate, useSystemFonts, ...paintOptions } = options;
  const validatedOptions = validatePaintOptions(paintOptions);
  if (validatedOptions.signal?.aborted) throw validatedOptions.signal.reason;

  const resolution = await resolveDocumentInput(resolveDocument, input, {
    referenceDate,
    useSystemFonts,
    signal: validatedOptions.signal,
  });
  const { pages } = await paint(resolution, validatedOptions);
  return Object.freeze({
    report: resolution.report,
    pages,
    slides: resolution.slides,
    slide: (id: string) => resolution.slide(id),
  });
}
