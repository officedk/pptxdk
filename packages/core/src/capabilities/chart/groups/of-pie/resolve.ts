import type { ParsedOfPieGroup } from "../../chart-model.ts";
import { categorySeries, type GroupResolveContext } from "../resolve-context.ts";
import type { PieOfPieChartGroup, BarOfPieChartGroup } from "./types.ts";

export function resolveOfPie(group: PieOfPieChartGroup | BarOfPieChartGroup, ctx: GroupResolveContext): ParsedOfPieGroup {
  const [series] = categorySeries(group,ctx);
  return {
    kind:group.kind, data:group.data, series:[series!], split:group.split ?? {kind:"auto"}, secondPlotSize:group.secondPlotSize ?? 75,
    gapWidth:group.gapWidth ?? 150, seriesLines: group.seriesLines ?? true, varyColors:group.varyColors,
    ...(group.explosion === undefined ? {} : {explosion:group.explosion}),
    ...(group.dataLabels === undefined ? {} : {dataLabels:group.dataLabels}),
  };
}
