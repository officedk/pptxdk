import type { ParsedOfPieGroup } from "../../chart-model.ts";
import { categorySeries, type GroupResolveContext } from "../resolve-context.ts";
import type { PieOfPieChartGroup, BarOfPieChartGroup } from "./types.ts";

export function resolveOfPie(group: PieOfPieChartGroup | BarOfPieChartGroup, ctx: GroupResolveContext): ParsedOfPieGroup {
  const series = categorySeries(group,ctx)[0]!;
  const summary = group.summarySlice;
  // Office reserves index N for the aggregate's formatting. The workbook and animation
  // still use the original N values and never acquire a synthetic observation.
  const labels = summary?.dataLabels;
  const points = summary === undefined ? series.points : {
    ...series.points,
    [series.values.length]: {
      color: summary.fill, line: summary.border,
      dataLabels: labels === false || summary.label === undefined ? labels : {text:summary.label,...labels},
    },
  };
  return {
    kind:group.kind, data:group.data, series:[{...series, points}], split:group.split ?? {kind:"auto"}, secondPlotSize:group.secondPlotSize ?? 75,
    gapWidth:group.gapWidth ?? 150, seriesLines: group.seriesLines ?? true, varyColors:group.varyColors,
    ...(group.explosion === undefined ? {} : {explosion:group.explosion}),
    ...(group.dataLabels === undefined ? {} : {dataLabels:group.dataLabels}),
  };
}
