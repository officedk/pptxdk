import {
  invalidPaintOptionsError,
  invalidResolveOptionsError,
  type CommonNode,
  type DeclarationContainer,
} from "@pptxdk/core/kernel";
import {
  paint,
  validatePaintOptions,
  type PreviewResult,
} from "@pptxdk/preview";
import type { ReactNode } from "react";

import { resolveDocumentInput } from "./compose.ts";
import {
  isOptionRecord,
  previewOptionsSchema,
  type PreviewOptions,
} from "./options.ts";
import { validateCapabilityNames } from "./select-capabilities.ts";

function parsePreviewOptions(options: PreviewOptions): PreviewOptions {
  if (!isOptionRecord(options)) {
    validatePaintOptions(options);
  }
  const parsed = previewOptionsSchema.safeParse(options);
  if (!parsed.success) {
    const field = parsed.error.issues[0]?.path[0];
    if (field === "pages" || field === "signal") {
      throw invalidPaintOptionsError(parsed.error);
    }
    if (field === "capabilities") {
      validateCapabilityNames(options["capabilities"]);
    }
    throw invalidResolveOptionsError(parsed.error);
  }
  return parsed.data;
}

export async function runPreview(
  input: ReactNode | CommonNode | DeclarationContainer,
  options: PreviewOptions = {},
): Promise<PreviewResult> {
  const { capabilities, referenceDate, fonts, ...paintOptions } =
    parsePreviewOptions(options);
  if (paintOptions.signal?.aborted) throw paintOptions.signal.reason;

  const resolution = await resolveDocumentInput(input, {
    ...(capabilities === undefined ? {} : { capabilities }),
    ...(fonts === undefined ? {} : { fonts }),
    ...(referenceDate === undefined ? {} : { referenceDate }),
    ...(paintOptions.signal === undefined
      ? {}
      : { signal: paintOptions.signal }),
  });
  const { pages } = await paint(resolution, paintOptions);
  return Object.freeze({
    report: resolution.report,
    pages,
    slides: resolution.slides,
    slide: (id: string) => resolution.slide(id),
  });
}
