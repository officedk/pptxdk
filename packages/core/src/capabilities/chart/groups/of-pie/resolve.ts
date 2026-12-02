import type { ParsedOfPieGroup } from "../../chart-model.ts";
import { validateCircularLeaderLines } from "../../circular-series.ts";
import { type GroupResolveContext } from "../resolve-context.ts";
import type { PieOfPieChartGroup, BarOfPieChartGroup } from "./types.ts";

export function resolveOfPie(
  group: PieOfPieChartGroup | BarOfPieChartGroup,
  ctx: GroupResolveContext,
): ParsedOfPieGroup {
  const original = group.series[0];
  const summary = group.summarySlice;
  // Office reserves index N for the aggregate's formatting. The workbook and animation
  // still use the original N values and never acquire a synthetic observation.
  const labels = summary?.dataLabels;
  const points =
    summary === undefined
      ? original.points
      : {
          ...original.points,
          [original.values.length]: {
            color: summary.fill,
            line: summary.border === "none" ? undefined : summary.border,
            dataLabels:
              labels === false || summary.label === undefined
                ? labels
                : { text: summary.label, ...labels },
          },
        };
  const series = {
    ...original,
    categories: group.data.categories,
    groupSeriesIndex: 0,
    groupIndex: ctx.groupIndex,
    seriesIndex: ctx.firstSeriesIndex,
    points,
  };
  validateCircularLeaderLines(
    group.kind,
    group.dataLabels,
    [series],
    ctx.groupIndex,
  );
  return {
    kind: group.kind,
    data: group.data,
    summarySlice: summary,
    series: [series],
    split: group.split ?? { kind: "auto" },
    secondPlotSize: group.secondPlotSize ?? 75,
    gapWidth: group.gapWidth ?? 150,
    seriesLines: group.seriesLines ?? true,
    varyColors: group.varyColors,
    ...(group.explosion === undefined ? {} : { explosion: group.explosion }),
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
