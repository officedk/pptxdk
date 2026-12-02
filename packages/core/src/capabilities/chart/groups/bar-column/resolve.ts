import type { ParsedColumnOrBarGroup } from "#chart/chart-model.ts";

import {
  categoryAxes,
  categorySeries,
  type GroupResolveContext,
} from "../resolve-context.ts";
import type { ColumnOrBarChartGroup } from "./types.ts";
export function resolveBarColumn(
  group: ColumnOrBarChartGroup,
  ctx: GroupResolveContext,
): ParsedColumnOrBarGroup {
  return {
    kind: group.kind,
    data:
      group.data.kind === "date-categories"
        ? { kind: "shared-categories", categories: group.data.dates }
        : group.data,
    varyColors: group.varyColors,
    seriesLines: group.seriesLines,
    axes: categoryAxes(ctx),
    series: categorySeries(group, ctx),
    stacking: group.stacking ?? "clustered",
    gapWidth: group.gapWidth ?? 150,
    ...(group.overlap === undefined ? {} : { overlap: group.overlap }),
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
