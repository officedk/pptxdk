import type { ColorValue, ThemeContext } from "#/kernel/capability.ts";
import type { ChartLine } from "#chart/chart-types.ts";

import {
  chartAccentSlot,
  resolveChartLineStroke,
  strokeAttrs,
  type ResolvedStroke,
} from "./style.ts";
export type Point2D = {
  readonly x: number;
  readonly y: number;
};

/**
 * Computes Catmull-Rom cubic Bezier control points (tension = 1/6) for segment `pCurr -> pNext`.
 */
export function catmullRomControlPoints(
  pPrev: Point2D,
  pCurr: Point2D,
  pNext: Point2D,
  pNext2: Point2D,
): { readonly c1: Point2D; readonly c2: Point2D } {
  return {
    c1: {
      x: pCurr.x + (pNext.x - pPrev.x) / 6,
      y: pCurr.y + (pNext.y - pPrev.y) / 6,
    },
    c2: {
      x: pNext.x - (pNext2.x - pCurr.x) / 6,
      y: pNext.y - (pNext2.y - pCurr.y) / 6,
    },
  };
}

/**
 * Builds an SVG polyline or Catmull-Rom cubic Bezier path for a contiguous point sequence.
 */
export function buildSmoothOrLinearPath(
  points: readonly Point2D[],
  smooth: boolean,
): string {
  if (points.length === 0) return "";
  const first = points[0]!;
  if (points.length === 1) return `M${first.x} ${first.y}`;
  if (!smooth || points.length === 2) {
    return (
      `M${first.x} ${first.y}` +
      points
        .slice(1)
        .map((p) => `L${p.x} ${p.y}`)
        .join("")
    );
  }
  const cmds: string[] = [`M${first.x} ${first.y}`];
  for (let i = 0; i < points.length - 1; i += 1) {
    const pPrev = points[Math.max(0, i - 1)]!;
    const pCurr = points[i]!;
    const pNext = points[i + 1]!;
    const pNext2 = points[Math.min(points.length - 1, i + 2)]!;
    const { c1, c2 } = catmullRomControlPoints(pPrev, pCurr, pNext, pNext2);
    cmds.push(`C${c1.x} ${c1.y} ${c2.x} ${c2.y} ${pNext.x} ${pNext.y}`);
  }
  return cmds.join("");
}

export function strokesEqual(a: ResolvedStroke, b: ResolvedStroke): boolean {
  return (
    a.hex === b.hex &&
    a.alpha === b.alpha &&
    a.width === b.width &&
    a.dashArray === b.dashArray
  );
}

/**
 * Renders a contiguous line run while respecting per-point line/color overrides on incoming segments.
 */
export function renderStyledLineRun<T extends Point2D>(options: {
  readonly run: readonly T[];
  readonly smooth: boolean;
  readonly baseStroke: ResolvedStroke;
  readonly segmentStrokeOf: (point: T) => ResolvedStroke;
}): string {
  const { run, smooth, baseStroke, segmentStrokeOf } = options;
  if (run.length === 0) return "";
  if (run.length === 1) {
    return "";
  }

  const segStrokes = run.slice(1).map((pt) => segmentStrokeOf(pt));
  const allMatchBase = segStrokes.every((st) => strokesEqual(st, baseStroke));
  if (allMatchBase) {
    const d = buildSmoothOrLinearPath(run, smooth);
    return `<path d="${d}" fill="none" ${strokeAttrs(baseStroke)} stroke-linejoin="round" stroke-linecap="round"/>`;
  }

  // Batch consecutive segments sharing the same resolved stroke to keep SVG compact.
  const parts: string[] = [];
  let segIdx = 0;
  while (segIdx < segStrokes.length) {
    const st = segStrokes[segIdx]!;
    const startSeg = segIdx;
    while (
      segIdx < segStrokes.length &&
      strokesEqual(segStrokes[segIdx]!, st)
    ) {
      segIdx += 1;
    }
    const endSeg = segIdx;
    const cmds: string[] = [`M${run[startSeg]!.x} ${run[startSeg]!.y}`];
    for (let i = startSeg; i < endSeg; i += 1) {
      const pCurr = run[i]!;
      const pNext = run[i + 1]!;
      if (!smooth || run.length === 2) {
        cmds.push(`L${pNext.x} ${pNext.y}`);
      } else {
        const pPrev = run[Math.max(0, i - 1)]!;
        const pNext2 = run[Math.min(run.length - 1, i + 2)]!;
        const { c1, c2 } = catmullRomControlPoints(pPrev, pCurr, pNext, pNext2);
        cmds.push(`C${c1.x} ${c1.y} ${c2.x} ${c2.y} ${pNext.x} ${pNext.y}`);
      }
    }
    parts.push(
      `<path d="${cmds.join("")}" fill="none" ${strokeAttrs(st)} stroke-linejoin="round" stroke-linecap="round"/>`,
    );
  }
  return parts.join("");
}

export function resolvePointSegmentStroke(options: {
  readonly pointLine: ChartLine | undefined;
  readonly pointColor: ColorValue | undefined;
  readonly seriesLine: ChartLine | undefined;
  readonly seriesColor: ColorValue | undefined;
  readonly seriesIndex: number;
  readonly varyingPointIndex: number | undefined;
  readonly baseStroke: ResolvedStroke;
  readonly theme: ThemeContext;
}): ResolvedStroke {
  const {
    pointLine,
    varyingPointIndex,
    seriesLine,
    seriesColor,
    seriesIndex,
    baseStroke,
    theme,
  } = options;
  const pointColor =
    options.pointColor ??
    (varyingPointIndex !== undefined &&
    seriesLine?.color === undefined &&
    seriesColor === undefined
      ? chartAccentSlot(varyingPointIndex)
      : undefined);
  if (pointLine === undefined && pointColor === undefined) {
    return baseStroke;
  }
  const mergedLine: ChartLine | undefined =
    pointLine !== undefined
      ? {
          ...pointLine,
          ...(pointLine.color === undefined && pointColor !== undefined
            ? { color: pointColor }
            : {}),
        }
      : {
          ...seriesLine,
          color: pointColor!,
        };
  return resolveChartLineStroke(mergedLine, theme, {
    color:
      pointColor ??
      seriesLine?.color ??
      seriesColor ??
      chartAccentSlot(seriesIndex),
    width: baseStroke.width,
    alpha: baseStroke.alpha,
  })!;
}
