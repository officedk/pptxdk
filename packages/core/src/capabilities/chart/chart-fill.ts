import { z } from "zod";

import {
  gradientDefSvg,
  gradientFillXml,
  resolveGradientSpec,
} from "#/capabilities/shared/visual.ts";
import {
  colorValueSchema,
  isTextGradient,
  linearGradientSchema,
  radialGradientSchema,
  type ColorValue,
  type LinearGradient,
  type RadialGradient,
  type SchemeColorName,
  type ThemeContext,
} from "#/kernel/capability.ts";
import {
  A_NS,
  readDrawingColor,
  readGradientFill,
  type ImportDiagnostic,
  type ImportLocation,
  type XmlElementCursor,
} from "#/kernel/pptx-read/index.ts";
import { resolvedColorXml } from "#/kernel/pptx-write/xml.ts";

const chartAccentCycle = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
] as const;

/** Returns the cycling DrawingML `accent1..accent6` scheme slot for a zero-based series index. */
export function chartAccentSlot(seriesIndex: number): SchemeColorName {
  return chartAccentCycle[seriesIndex % chartAccentCycle.length]!;
}

/** Paint for a native chart shape. An explicit "none" suppresses its inherited fill. */
export type ChartFill = ColorValue | LinearGradient | RadialGradient | "none";

export const chartFillSchema: z.ZodType<ChartFill> = z.union([
  z.literal("none"),
  colorValueSchema,
  z
    .union([linearGradientSchema, radialGradientSchema])
    .refine(
      ({ stops }) =>
        stops.length >= 2 &&
        stops.every(({ position }) => position >= 0 && position <= 1),
      "Chart gradients require at least two stops with positions between 0 and 1",
    ),
]);

/** A shape fill can supply a default line color only when it is a solid color. */
export function solidChartColor(
  fill: ChartFill | undefined,
): ColorValue | undefined {
  return fill === "none" || (fill !== undefined && isTextGradient(fill))
    ? undefined
    : fill;
}

export function chartFillXml(fill: ChartFill, theme: ThemeContext): string {
  if (fill === "none") return "<a:noFill/>";
  if (isTextGradient(fill))
    return gradientFillXml(resolveGradientSpec(theme, fill, undefined, "fill"));
  return `<a:solidFill>${resolvedColorXml(theme.resolveColor(fill))}</a:solidFill>`;
}

export function chartFillPaint(
  fill: ChartFill,
  theme: ThemeContext,
  id: string,
  defs: string[],
): { paint: string; opacity: number } {
  if (fill === "none") return { paint: "none", opacity: 1 };
  if (isTextGradient(fill)) {
    defs.push(
      gradientDefSvg(id, resolveGradientSpec(theme, fill, undefined, "fill")),
    );
    return { paint: `url(#${id})`, opacity: 1 };
  }
  const color = theme.resolveColor(fill);
  return { paint: `#${color.hex}`, opacity: color.alpha ?? 1 };
}

/** Reads only the shape's fill choice, leaving line and effects for their own readers. */
export function readChartFill(
  spPr: XmlElementCursor,
  ctx: { location: ImportLocation; diagnostics: ImportDiagnostic[] },
): ChartFill | undefined {
  if (spPr.child(A_NS, "noFill") !== undefined) return "none";
  const gradient = spPr.child(A_NS, "gradFill");
  if (gradient !== undefined)
    return readGradientFill(gradient, ctx.location, ctx.diagnostics);
  const solid = spPr.child(A_NS, "solidFill");
  return solid === undefined
    ? undefined
    : readDrawingColor(solid, ctx.location, ctx.diagnostics);
}
