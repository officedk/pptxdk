import type { ColorValue } from "#/kernel/capability.ts";

import type {
  ChartAnalysisLine,
  ChartUpDownBars,
} from "../../analysis-lines.ts";
import type {
  CategorySeriesBase,
  ChartMarker,
  ChartErrorBars,
  ChartTrendline,
  ChartDataLabels,
  ChartPoint,
  ChartGroupData,
  ChartCategoryAxisReferences,
} from "../../chart-schema-fields.ts";

export type LineChartPoint = Omit<
  ChartPoint,
  "invertIfNegative" | "explosion" | "color"
> & {
  readonly color?: ColorValue | undefined;
  readonly invertIfNegative?: never;
  readonly explosion?: never;
};
export type AreaChartPoint = Omit<
  ChartPoint,
  "invertIfNegative" | "marker" | "explosion" | "color"
> & {
  readonly marker?: never;
  readonly invertIfNegative?: never;
  readonly explosion?: never;
  readonly color?: never;
};
export type LineChartSeries = Omit<
  CategorySeriesBase<LineChartPoint>,
  "color"
> & {
  readonly color?: ColorValue | undefined;
  readonly marker?: boolean | ChartMarker | undefined;
  readonly smooth?: boolean | undefined;
  readonly invertIfNegative?: never;
  readonly explosion?: never;
  readonly trendlines?: readonly ChartTrendline[] | undefined;
  readonly errorBars?: ChartErrorBars | undefined;
};
export type StackedLineChartSeries = Omit<LineChartSeries, "trendlines"> & {
  readonly trendlines?: never;
};
export type AreaChartSeries = CategorySeriesBase<AreaChartPoint> & {
  readonly marker?: never;
  readonly smooth?: never;
  readonly invertIfNegative?: never;
  readonly explosion?: never;
  readonly trendlines?: readonly ChartTrendline[] | undefined;
  readonly errorBars?: ChartErrorBars | undefined;
};
export type StackedAreaChartSeries = Omit<AreaChartSeries, "trendlines"> & {
  readonly trendlines?: never;
};

export type LineChartGroup = {
  readonly seriesLines?: never;
  readonly dropLines?: ChartAnalysisLine | undefined;
  readonly hiLowLines?: ChartAnalysisLine | undefined;
  readonly upDownBars?: boolean | ChartUpDownBars | undefined;
  readonly varyColors?: boolean | undefined;
  readonly kind: "line";
  readonly data: ChartGroupData;
  readonly axes?: ChartCategoryAxisReferences | undefined;
  readonly dataLabels?:
    | false
    | ChartDataLabels<"left" | "right" | "bottom" | "top" | "center">
    | undefined;
} & (
  | {
      readonly stacking?: undefined;
      readonly series: readonly LineChartSeries[];
    }
  | {
      readonly stacking: "stacked" | "percent";
      readonly series: readonly StackedLineChartSeries[];
    }
);

export type AreaChartGroup = {
  readonly seriesLines?: never;
  readonly dropLines?: ChartAnalysisLine | undefined;
  readonly hiLowLines?: never;
  readonly upDownBars?: never;
  readonly varyColors?: boolean | undefined;
  readonly kind: "area";
  readonly data: ChartGroupData;
  readonly axes?: ChartCategoryAxisReferences | undefined;
  readonly dataLabels?:
    | false
    | (Omit<ChartDataLabels, "position"> & { readonly position?: never })
    | undefined;
} & (
  | {
      readonly stacking?: undefined;
      readonly series: readonly AreaChartSeries[];
    }
  | {
      readonly stacking: "stacked" | "percent";
      readonly series: readonly StackedAreaChartSeries[];
    }
);

export type LineOrAreaChartGroup = LineChartGroup | AreaChartGroup;
