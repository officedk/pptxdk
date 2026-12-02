import { CapabilityError } from "#/kernel/capability.ts";
import type { ParsedScatterGroup } from "#chart/chart-model.ts";

import type { GroupResolveContext } from "../resolve-context.ts";
import type { ScatterChartGroup } from "./types.ts";
export function resolveScatter(
  group: ScatterChartGroup,
  ctx: GroupResolveContext,
): ParsedScatterGroup {
  if (ctx.axes?.kind !== "scatter")
    throw new CapabilityError(
      "invalid-chart-axes",
      "Missing X and Y axes",
      undefined,
      { field: `groups.${ctx.groupIndex}.axes` },
    );
  return {
    kind: "scatter",
    data: group.data,
    varyColors: group.varyColors,
    axes: { x: ctx.axes.x, y: ctx.axes.y },
    series: group.series.map((item, groupSeriesIndex) => ({
      ...item,
      groupIndex: ctx.groupIndex,
      groupSeriesIndex,
      seriesIndex: ctx.firstSeriesIndex + groupSeriesIndex,
    })),
    markers: group.markers ?? true,
    line: group.line ?? false,
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
