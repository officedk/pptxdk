import { isTextGradient, type ThemeContext } from "#/kernel/capability.ts";

import type { ChartFill } from "../../chart-fill.ts";

/** Opaque solids follow size-sign changes natively. All other fills require
 * a point override for the negative sizes visible in the current workbook. */
export function needsWhiteBubbleBase(
  fill: ChartFill,
  theme?: ThemeContext,
): boolean {
  if (fill === "none" || isTextGradient(fill)) return true;
  if (theme !== undefined) return (theme.resolveColor(fill).alpha ?? 1) < 1;
  return typeof fill === "object" && "alpha" in fill && (fill.alpha ?? 1) < 1;
}
