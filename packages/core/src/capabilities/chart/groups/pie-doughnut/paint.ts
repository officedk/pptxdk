import type { Rect } from "#/kernel/capability.ts";
import type {
  ParsedDoughnutGroup,
  ParsedPieGroup,
} from "#chart/chart-model.ts";
import { layoutSliceDataLabels } from "#chart/preview/data-labels.ts";

import {
  renderCircularSlices,
  type SliceGeometry,
} from "../../preview/circular-slices.ts";
import type { GroupPaintContext, PaintedGroup } from "../paint-context.ts";

function toScreenRadians(degreesClockwiseFromTop: number): number {
  return ((degreesClockwiseFromTop - 90) * Math.PI) / 180;
}

/** Places pie and doughnut slices, including their explosion offsets and label anchors. */
function layoutPieOrDoughnutGroup(options: {
  readonly group: ParsedPieGroup | ParsedDoughnutGroup;
  readonly groupIndex: number;
  readonly plotRect: Rect;
  readonly radiusScale: number;
}): readonly SliceGeometry[] {
  const { group, groupIndex, plotRect, radiusScale } = options;
  if (plotRect.width <= 0 || plotRect.height <= 0) return [];

  let maxExpRatio = 0;
  for (const series of group.series) {
    for (let j = 0; j < series.values.length; j += 1) {
      const val = series.values[j];
      if (
        val === null ||
        val === undefined ||
        !Number.isFinite(val) ||
        val <= 0
      ) {
        continue;
      }
      const exp =
        series.points?.[j]?.explosion ??
        series.explosion ??
        group.explosion ??
        0;
      const ratio = Math.min(Math.max(0, exp), 100) / 100;
      if (ratio > maxExpRatio) maxExpRatio = ratio;
    }
  }

  const rAvail = (Math.min(plotRect.width, plotRect.height) / 2) * radiusScale;
  const rOuterTotal = rAvail / (1 + maxExpRatio);
  const cx = plotRect.x + plotRect.width / 2;
  const cy = plotRect.y + plotRect.height / 2;

  const ringCount = group.kind === "pie" ? 1 : group.series.length;
  const holeRatio =
    group.kind === "doughnut"
      ? Math.max(0.1, Math.min(0.9, group.holeSize / 100))
      : 0;
  const rHole = rOuterTotal * holeRatio;
  const ringThickness = (rOuterTotal - rHole) / Math.max(1, ringCount);

  const anchors: SliceGeometry[] = [];

  for (let s = 0; s < group.series.length; s += 1) {
    const series = group.series[s]!;
    const rIn = group.kind === "pie" ? 0 : rHole + s * ringThickness;
    const rOut =
      group.kind === "pie" ? rOuterTotal : rHole + (s + 1) * ringThickness;

    let ringTotal = 0;
    let positiveCount = 0;
    for (const v of series.values) {
      if (v !== null && v !== undefined && Number.isFinite(v) && v > 0) {
        ringTotal += v;
        positiveCount += 1;
      }
    }
    if (ringTotal <= 0) continue;

    let currentDeg = group.firstSliceAngle;
    for (let j = 0; j < series.values.length; j += 1) {
      const val = series.values[j];
      if (
        val === null ||
        val === undefined ||
        !Number.isFinite(val) ||
        val <= 0
      ) {
        continue;
      }

      const spanDeg = (val / ringTotal) * 360;
      const startDeg = currentDeg;
      const endDeg = startDeg + spanDeg;
      const midDeg = startDeg + spanDeg / 2;
      currentDeg = endDeg;

      const startRad = toScreenRadians(startDeg);
      const endRad = toScreenRadians(endDeg);
      const midRad = toScreenRadians(midDeg);

      const point = series.points?.[j];
      const exp = point?.explosion ?? series.explosion ?? group.explosion ?? 0;
      const expOffset = rOuterTotal * (Math.min(Math.max(0, exp), 100) / 100);
      const ox = cx + expOffset * Math.cos(midRad);
      const oy = cy + expOffset * Math.sin(midRad);

      anchors.push({
        kind: "slice",
        groupIndex,
        seriesIndex: series.seriesIndex,
        groupSeriesIndex: s,
        pointIndex: j,
        value: val,
        category: series.categories[j] ?? "",
        seriesName: series.name,
        cx: ox,
        cy: oy,
        innerR: rIn,
        outerR: rOut,
        startAngleRad: startRad,
        endAngleRad: endRad,
        midAngleRad: midRad,
        sliceSum: ringTotal,
        percent: val / ringTotal,
        spanDeg,
        needsSeparator: positiveCount > 1 || ringCount > 1,
      });
    }
  }

  return anchors;
}

export function paintCircular(
  group: ParsedPieGroup | ParsedDoughnutGroup,
  context: GroupPaintContext,
): PaintedGroup {
  const options = {
    group,
    groupIndex: context.groupIndex,
    plotRect: context.plotRect,
  };
  let slices = layoutPieOrDoughnutGroup({
    ...options,
    radiusScale: context.manualPlot ? 1 : 0.88,
  });
  let labels = layoutSliceDataLabels(group, slices, context);
  if (!context.manualPlot && labels.some((label) => label.outside)) {
    slices = layoutPieOrDoughnutGroup({ ...options, radiusScale: 0.68 });
    labels = layoutSliceDataLabels(group, slices, context);
  }
  return {
    svg: renderCircularSlices(group, slices, context.theme, context.paintFill),
    anchors: slices,
    sliceLabels: labels,
  };
}
