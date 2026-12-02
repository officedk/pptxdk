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
    data: group.data,
    varyColors: group.varyColors,
    axes: categoryAxes(ctx),
    series: categorySeries(group, ctx),
    stacking: group.stacking ?? "clustered",
    gapWidth: group.gapWidth ?? 150,
    ...(group.overlap === undefined ? {} : { overlap: group.overlap }),
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
