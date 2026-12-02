import { CapabilityError } from "#/kernel/capability.ts";
import type { ParsedBubbleGroup } from "#chart/chart-model.ts";

import type { GroupResolveContext } from "../resolve-context.ts";
import type { BubbleChartGroup } from "./types.ts";

export function resolveBubble(
  group: BubbleChartGroup,
  ctx: GroupResolveContext,
): ParsedBubbleGroup {
  if (ctx.axes?.kind !== "xy")
    throw new CapabilityError("invalid-chart-axes", "Missing X and Y axes");
  for (const [index, series] of group.series.entries()) {
    if (
      series.x.length !== series.y.length ||
      series.x.length !== series.size.length
    ) {
      throw new CapabilityError(
        "invalid-observation-data",
        `Series "${series.name}" must contain equal numbers of X, Y and size observations`,
        undefined,
        { field: `groups.${ctx.groupIndex}.series.${index}` },
      );
    }
  }
  return {
    ...group,
    axes: { x: ctx.axes.x, y: ctx.axes.y },
    series: group.series.map((series, groupSeriesIndex) => ({
      ...series,
      groupIndex: ctx.groupIndex,
      groupSeriesIndex,
      seriesIndex: ctx.firstSeriesIndex + groupSeriesIndex,
    })),
  };
}
