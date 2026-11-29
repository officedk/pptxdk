import { type Resolution, type ResolutionReport } from "@pptxdk/core/kernel";
import type { PreviewTransform } from "@pptxdk/core/kernel";
import type { CommonNode } from "@pptxdk/core/kernel";
import {
  PreviewPageRangeError,
  paint,
  paintOptionsSchema,
  previewErrorSchema,
  previewOptionsSchema,
  previewPageNumberSchema,
  previewPagesSchema,
  previewPlaceholderSchema,
  screenGeometrySchema,
  screenPointSchema,
  type PreviewError,
  type PreviewOptions,
  type PreviewPlaceholder,
  type PreviewResult,
} from "@pptxdk/preview";
import type { ReactNode } from "react";

import { runPreview } from "./preview-result.ts";

/** Resolves an editable document or JSX and renders selected pages. */
export function preview(
  input: ReactNode | CommonNode,
  options: PreviewOptions = {},
): Promise<PreviewResult> {
  return runPreview(input, options);
}

export {
  PreviewPageRangeError,
  paint,
  paintOptionsSchema,
  previewErrorSchema,
  previewOptionsSchema,
  previewPageNumberSchema,
  previewPagesSchema,
  previewPlaceholderSchema,
  screenGeometrySchema,
  screenPointSchema,
};
export type {
  PreviewError,
  PreviewPlaceholder,
  PreviewTransform,
  Resolution,
  ResolutionReport,
};
export type {
  PaintOptions,
  PaintResult,
  PreviewNode,
  PreviewOptions,
  PreviewPageResult,
  PreviewResult,
  ScreenGeometry,
  ScreenPoint,
} from "@pptxdk/preview";
