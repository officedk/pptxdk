import { CapabilityError } from "#/kernel/capability.ts";
import type { ResolvedParsedGroupAxes } from "#chart/chart-axes.ts";
import type {
  ParsedChartSeries,
  ResolvedCartesianAxes,
} from "#chart/chart-model.ts";
import type { ChartGroup } from "#chart/chart-types.ts";

export interface GroupResolveContext {
  readonly groupIndex: number;
  readonly firstSeriesIndex: number;
  readonly axes: ResolvedParsedGroupAxes;
}

export function categoryAxes(
  context: GroupResolveContext,
): ResolvedCartesianAxes {
  if (context.axes?.kind !== "category") {
    throw new CapabilityError(
      "invalid-chart-axes",
      "Missing category and value axes",
      undefined,
      { field: `groups.${context.groupIndex}.axes` },
    );
  }
  return { category: context.axes.category, value: context.axes.value };
}

export function categorySeries(
  group: Exclude<ChartGroup, { kind: "scatter" | "bubble" | "stock" }>,
  context: GroupResolveContext,
): ParsedChartSeries[] {
  return group.series.map((item, groupSeriesIndex) => {
    const categories =
      group.data.kind === "shared-categories"
        ? group.data.categories
        : group.data.kind === "date-categories"
          ? group.data.dates
          : "categories" in item
            ? item.categories
            : undefined;
    if (categories === undefined)
      throw new Error("Independent ring has no category domain");
    return {
      ...item,
      categories,
      groupSeriesIndex,
      groupIndex: context.groupIndex,
      seriesIndex: context.firstSeriesIndex + groupSeriesIndex,
    };
  });
}
