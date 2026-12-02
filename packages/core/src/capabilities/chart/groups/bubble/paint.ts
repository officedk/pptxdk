import { solidChartColor } from "#chart/chart-fill.ts";
import type { ParsedBubbleGroup } from "#chart/chart-model.ts";
import {
  chartAccentSlot,
  resolveChartLineStroke,
  strokeAttrs,
} from "#chart/preview/style.ts";
import type { PlottedPointAnchor } from "#chart/preview/types.ts";

import type { GroupPaintContext, PaintedGroup } from "../paint-context.ts";

export function paintBubble(
  group: ParsedBubbleGroup,
  { scales, plotRect, theme, groupIndex, paintFill }: GroupPaintContext,
): PaintedGroup {
  const xAxis = scales.get(group.axes.x.name);
  const yAxis = scales.get(group.axes.y.name);
  const anchors: PlottedPointAnchor[] = [];
  const parts: string[] = [];
  const scale = group.bubbleScale ?? 100;
  if (xAxis?.kind !== "value" || yAxis?.kind !== "value" || scale === 0)
    return { svg: "", anchors };
  const observations = group.series.flatMap((series) =>
    series.size.flatMap((size, index) => {
      const x = series.x[index];
      const y = series.y[index];
      if (
        size === null ||
        size === 0 ||
        (size < 0 && !group.showNegativeBubbles) ||
        x == null ||
        y == null ||
        (xAxis.logBase !== undefined && x <= 0) ||
        (yAxis.logBase !== undefined && y <= 0)
      )
        return [];
      return [{ series, index, x, y, size }];
    }),
  );
  const largest = observations.reduce(
    (max, point) => Math.max(max, Math.abs(point.size)),
    0,
  );
  // Scale sizes together so equal observations in different series have equal diameters.
  const maxRadius =
    Math.min(plotRect.width, plotRect.height) * 0.125 * (scale / 100);
  for (const { series, index, x, y, size } of observations) {
    const fraction = Math.abs(size) / largest;
    const radius =
      maxRadius *
      (group.sizeRepresents === "width" ? fraction : Math.sqrt(fraction));
    const point = series.points?.[index];
    const accent = chartAccentSlot(
      group.varyColors ? index : series.seriesIndex,
    );
    const color = point?.color ?? series.color ?? accent;
    const fill = paintFill(size < 0 ? "#FFFFFF" : color);
    const stroke = resolveChartLineStroke(point?.line ?? series.line, theme, {
      color: solidChartColor(color) ?? accent,
      width: 1,
    })!;
    const cx = xAxis.valueToScreen(x, plotRect);
    const cy = yAxis.valueToScreen(y, plotRect);
    parts.push(
      `<circle cx="${cx}" cy="${cy}" r="${radius}" fill="${fill.paint}" fill-opacity="${fill.opacity}" ${strokeAttrs(stroke)}/>`,
    );
    anchors.push({
      kind: "point",
      groupIndex,
      seriesIndex: series.seriesIndex,
      groupSeriesIndex: series.groupSeriesIndex,
      pointIndex: index,
      value: y,
      xValue: x,
      x: cx,
      y: cy,
      seriesName: series.name,
      markerRadius: radius,
    });
  }
  return { svg: parts.join(""), anchors };
}
