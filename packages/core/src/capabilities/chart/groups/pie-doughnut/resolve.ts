import { CapabilityError } from "#/kernel/capability.ts";
import {
  hasVisibleSeriesDataLabels,
  mergeDataLabels,
} from "#chart/chart-labels.ts";
import type {
  ParsedPieGroup,
  ParsedDoughnutGroup,
} from "#chart/chart-model.ts";

import {
  categorySeries,
  type GroupResolveContext,
} from "../resolve-context.ts";
import type { PieChartGroup, DoughnutChartGroup } from "./types.ts";
export function resolveCircular(
  group: PieChartGroup | DoughnutChartGroup,
  ctx: GroupResolveContext,
): ParsedPieGroup | ParsedDoughnutGroup {
  const series = categorySeries(group, ctx);
  for (const item of series) {
    const labels = mergeDataLabels(group.dataLabels, item.dataLabels);
    if (
      labels &&
      labels.leaderLines &&
      !hasVisibleSeriesDataLabels(group.kind, labels, item.points)
    ) {
      const owner =
        item.dataLabels && item.dataLabels.leaderLines !== undefined
          ? `groups.${ctx.groupIndex}.series.${item.groupSeriesIndex}`
          : `groups.${ctx.groupIndex}`;
      throw new CapabilityError(
        "invalid-data-labels",
        "leaderLines requires at least one visible data label",
        undefined,
        { field: `${owner}.dataLabels.leaderLines` },
      );
    }
  }
  const common = {
    varyColors: group.varyColors,
    firstSliceAngle: group.firstSliceAngle ?? 0,
    ...(group.explosion === undefined ? {} : { explosion: group.explosion }),
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
  if (group.kind === "doughnut")
    return {
      ...common,
      kind: "doughnut",
      data: group.data,
      series,
      holeSize: group.holeSize ?? 50,
    };
  const first = series[0];
  if (first === undefined || series.length !== 1)
    throw new CapabilityError(
      "invalid-data",
      "A pie chart requires one data series",
      undefined,
      { field: `groups.${ctx.groupIndex}.series` },
    );
  return { ...common, kind: "pie", data: group.data, series: [first] };
}
