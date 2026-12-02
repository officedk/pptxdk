import type { ParsedLineGroup, ParsedAreaGroup } from "#chart/chart-model.ts";

import {
  categoryAxes,
  categorySeries,
  type GroupResolveContext,
} from "../resolve-context.ts";
import type { LineOrAreaChartGroup } from "./types.ts";
export function resolveLineArea(
  group: LineOrAreaChartGroup,
  ctx: GroupResolveContext,
): ParsedLineGroup | ParsedAreaGroup {
  return {
    kind: group.kind,
    data:
      group.data.kind === "date-categories"
        ? { kind: "shared-categories", categories: group.data.dates }
        : group.data,
    varyColors: group.varyColors,
    dropLines: group.dropLines,
    ...(group.kind === "line"
      ? { hiLowLines: group.hiLowLines, upDownBars: group.upDownBars }
      : {}),
    axes: categoryAxes(ctx),
    series: categorySeries(group, ctx),
    stacking: group.stacking ?? "standard",
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
