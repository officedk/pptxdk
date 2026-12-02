import type { ParsedRadarGroup } from "../../chart-model.ts";
import {
  categoryAxes,
  categorySeries,
  type GroupResolveContext,
} from "../resolve-context.ts";
import type { RadarChartGroup } from "./types.ts";

export function resolveRadar(
  group: RadarChartGroup,
  ctx: GroupResolveContext,
): ParsedRadarGroup {
  return {
    kind: "radar",
    data: group.data,
    axes: categoryAxes(ctx),
    series: categorySeries(group, ctx),
    filled: group.filled ?? false,
    markers: group.markers ?? false,
    varyColors: group.varyColors,
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
