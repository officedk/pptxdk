import type { ParsedStockGroup } from "../../chart-model.ts";
import { categoryAxes, type GroupResolveContext } from "../resolve-context.ts";
import { orderedPrices } from "./prices.ts";
import type { StockChartGroup } from "./types.ts";

export function resolveStock(
  group: StockChartGroup,
  ctx: GroupResolveContext,
): ParsedStockGroup {
  const categories =
    group.data.kind === "date-categories"
      ? group.data.dates
      : group.data.categories;
  const slots = orderedPrices(group);
  return {
    kind: "stock",
    data: { kind: "shared-categories", categories },
    axes: categoryAxes(ctx),
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
    hiLowLines: group.hiLowLines ?? true,
    dropLines: group.dropLines,
    upDownBars: group.open ? (group.upDownBars ?? true) : undefined,
    series: slots.map((slot, groupSeriesIndex) => ({
      ...slot,
      categories,
      marker:
        slot.marker ??
        (!group.open && groupSeriesIndex === 2
          ? { symbol: "dot", size: 5, fill: "dk1" }
          : false),
      groupIndex: ctx.groupIndex,
      groupSeriesIndex,
      seriesIndex: ctx.firstSeriesIndex + groupSeriesIndex,
    })),
  };
}
