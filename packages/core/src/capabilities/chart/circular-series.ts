import { CapabilityError } from "#/kernel/capability.ts";

import { hasVisibleSeriesDataLabels, mergeDataLabels } from "./chart-labels.ts";
import type { ParsedChartSeries } from "./chart-model.ts";
import type {
  ChartDataLabelSettings,
  ChartKind,
} from "./chart-schema-fields.ts";
import type { CategorySeriesBase, ChartPoint } from "./chart-schema-fields.ts";
export type CircularChartPoint = Omit<
  ChartPoint,
  "invertIfNegative" | "marker"
> & { readonly invertIfNegative?: never; readonly marker?: never };
export type CircularChartSeries = CategorySeriesBase<CircularChartPoint> & {
  readonly invertIfNegative?: never;
  readonly marker?: never;
  readonly smooth?: never;
  readonly explosion?: number | undefined;
  readonly trendlines?: never;
  readonly errorBars?: never;
};

export function validateCircularLeaderLines(
  kind: ChartKind,
  groupLabels: false | ChartDataLabelSettings | undefined,
  series: readonly ParsedChartSeries[],
  groupIndex: number,
) {
  for (const item of series) {
    const labels = mergeDataLabels(groupLabels, item.dataLabels);
    if (
      labels &&
      labels.leaderLines &&
      !hasVisibleSeriesDataLabels(kind, labels, item.points)
    ) {
      const owner =
        item.dataLabels && item.dataLabels.leaderLines !== undefined
          ? `groups.${groupIndex}.series.${item.groupSeriesIndex}`
          : `groups.${groupIndex}`;
      throw new CapabilityError(
        "invalid-data-labels",
        "leaderLines requires at least one visible data label",
        undefined,
        { field: `${owner}.dataLabels.leaderLines` },
      );
    }
  }
}
