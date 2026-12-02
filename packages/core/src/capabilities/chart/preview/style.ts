import type {
  ColorValue,
  ResolvedColor,
  SchemeColorName,
  ThemeContext,
} from "#/kernel/capability.ts";
import { chartFillPaint, type ChartFill } from "#chart/chart-fill.ts";
import type { ChartLine, ChartLineDash } from "#chart/chart-types.ts";

import type { ChartTextClipAllocator } from "./text-render.ts";
import { assertNever } from "./types.ts";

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

/** Resolves a series or point fill color, falling back to the theme accent cycle. */
export function resolveSeriesColor(
  color: ColorValue | undefined,
  seriesIndex: number,
  theme: ThemeContext,
): ResolvedColor {
  return theme.resolveColor(color ?? chartAccentSlot(seriesIndex));
}

export type ChartFillPainter = (fill: ChartFill) => {
  paint: string;
  opacity: number;
};

/** Reuse one SVG paint server for repeated points and their legend swatch. */
export function createChartFillPainter(
  theme: ThemeContext,
  allocator: ChartTextClipAllocator,
): ChartFillPainter {
  const cache = new Map<ChartFill, ReturnType<ChartFillPainter>>();
  return (fill) => {
    let paint = cache.get(fill);
    if (paint === undefined) {
      paint = chartFillPaint(
        fill,
        theme,
        allocator.nextClipId(),
        allocator.defs,
      );
      cache.set(fill, paint);
    }
    return paint;
  };
}

/** Maps an OOXML preset chart line dash pattern to an SVG stroke-dasharray string. */
export function chartLineDashArray(
  dash: ChartLineDash | undefined,
  width: number,
): string | undefined {
  if (dash === undefined) return undefined;
  const w = Math.max(1, width);
  switch (dash) {
    case "solid":
      return undefined;
    case "dash":
      return `${4 * w} ${3 * w}`;
    case "dot":
      return `${w} ${2 * w}`;
    case "dashDot":
      return `${4 * w} ${2 * w} ${w} ${2 * w}`;
    case "longDash":
      return `${8 * w} ${3 * w}`;
    case "longDashDot":
      return `${8 * w} ${2 * w} ${w} ${2 * w}`;
    case "longDashDotDot":
      return `${8 * w} ${2 * w} ${w} ${2 * w} ${w} ${2 * w}`;
  }
  return assertNever(dash);
}

export type ResolvedStroke = {
  readonly hex: string;
  readonly alpha: number;
  readonly width: number;
  readonly dashArray?: string;
};

/** Resolves a ChartLine declaration into SVG stroke attributes. */
export function resolveChartLineStroke(
  line: boolean | ChartLine | undefined,
  theme: ThemeContext,
  defaults: {
    readonly color?: ColorValue;
    readonly width?: number;
    readonly alpha?: number;
  } = {},
): ResolvedStroke | undefined {
  if (line === false) return undefined;
  if (line === undefined || line === true) {
    const resolved = theme.resolveColor(defaults.color ?? "dk1");
    return {
      hex: resolved.hex,
      alpha: (resolved.alpha ?? 1) * (defaults.alpha ?? 1),
      width: defaults.width ?? 1,
    };
  }
  const resolved = theme.resolveColor(line.color ?? defaults.color ?? "dk1");
  const width = line.width ?? defaults.width ?? 1;
  const dashArray = chartLineDashArray(line.dash, width);
  return {
    hex: resolved.hex,
    alpha: resolved.alpha ?? 1,
    width,
    ...(dashArray === undefined ? {} : { dashArray }),
  };
}

/** Formats SVG stroke attributes string from a resolved stroke. */
export function strokeAttrs(stroke: ResolvedStroke): string {
  const dash =
    stroke.dashArray === undefined
      ? ""
      : ` stroke-dasharray="${stroke.dashArray}"`;
  return `stroke="#${stroke.hex}" stroke-opacity="${stroke.alpha}" stroke-width="${stroke.width}"${dash}`;
}
