import {
  isTextGradient,
  type ColorValue,
  type ThemeContext,
} from "#/kernel/capability.ts";

import type { ChartFill } from "../../chart-fill.ts";

export type BubbleFillMode = "native" | "opaque-gradient" | "transparent";

/** Written color references carry their effective alpha. Author colors can also
 * acquire alpha from the current theme, so emission resolves them first. */
export function bubbleFillMode(
  fill: ChartFill | undefined,
  theme?: ThemeContext,
): BubbleFillMode {
  function opaque(color: ColorValue) {
    if (theme !== undefined)
      return (theme.resolveColor(color).alpha ?? 1) === 1;
    return (
      typeof color !== "object" ||
      !("alpha" in color) ||
      (color.alpha ?? 1) === 1
    );
  }
  if (fill === undefined) return "native";
  if (fill === "none") return "transparent";
  if (isTextGradient(fill))
    return fill.stops.every(({ color }) => opaque(color))
      ? "opaque-gradient"
      : "transparent";
  return opaque(fill) ? "native" : "transparent";
}
