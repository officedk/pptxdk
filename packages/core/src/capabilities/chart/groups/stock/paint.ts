import type { ParsedStockGroup } from "../../chart-model.ts";
import { renderCategoryAnalysis } from "../../preview/analysis-lines.ts";
import {
  renderMarkerSvg,
  resolveEffectiveMarker,
} from "../../preview/markers.ts";
import { resolveAxisCrossingScreen } from "../../preview/scales.ts";
import type { PlottedCartesianPointAnchor } from "../../preview/types.ts";
import type { GroupPaintContext, PaintedGroup } from "../paint-context.ts";

export function paintStock(
  group: ParsedStockGroup,
  ctx: GroupPaintContext,
): PaintedGroup {
  const domain = ctx.scales.get(group.axes.category.name);
  const scale = ctx.scales.get(group.axes.value.name);
  const anchors: PlottedCartesianPointAnchor[] = [];
  if (domain?.kind !== "category" || scale?.kind !== "value")
    return { anchors, svg: "" };
  const markers: string[] = [];
  for (const series of group.series) {
    for (const [pointIndex, value] of series.values.entries()) {
      if (value === null || (scale.logBase !== undefined && value <= 0))
        continue;
      const x = domain.indexToScreen(pointIndex, ctx.plotRect),
        y = scale.valueToScreen(value, ctx.plotRect);
      const marker = resolveEffectiveMarker({
        groupDefaultEnabled: false,
        seriesMarker: series.marker,
        pointMarker: series.points?.[pointIndex]?.marker,
        seriesColor: undefined,
        pointColor: undefined,
        seriesIndex: series.seriesIndex,
        theme: ctx.theme,
      });
      if (marker) markers.push(renderMarkerSvg(x, y, marker, ctx.paintFill));
      anchors.push({
        kind: "point",
        groupIndex: ctx.groupIndex,
        groupSeriesIndex: series.groupSeriesIndex,
        seriesIndex: series.seriesIndex,
        pointIndex,
        value,
        category: series.categories[pointIndex]!,
        seriesName: series.name,
        x,
        y,
        ...(marker && { markerRadius: marker.radius }),
      });
    }
  }
  const analysis = renderCategoryAnalysis({
    ...group,
    anchors,
    seriesCount: group.series.length,
    crossing: resolveAxisCrossingScreen(
      group.axes.category,
      scale,
      ctx.plotRect,
    ),
    slotWidth: domain.slotSpan(ctx.plotRect),
    theme: ctx.theme,
    paintFill: ctx.paintFill,
  });
  return { anchors, svg: analysis + markers.join("") };
}
