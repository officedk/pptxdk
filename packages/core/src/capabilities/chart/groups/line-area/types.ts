import type { CategorySeriesBase, ChartMarker, ChartErrorBars, ChartTrendline, ChartDataLabels, ChartPoint, SharedCategoryData, ChartCategoryAxisReferences } from "../../chart-schemas.ts";

export type LineChartPoint = Omit<ChartPoint, "explosion"> & { readonly explosion?: never };
export type AreaChartPoint = Omit<ChartPoint, "marker" | "explosion" | "color"> & { readonly marker?: never; readonly explosion?: never; readonly color?: never };
export type LineChartSeries = CategorySeriesBase<LineChartPoint> & {
  readonly marker?: boolean | ChartMarker | undefined;
  readonly smooth?: boolean | undefined;
  readonly explosion?: never;
  readonly trendlines?: readonly ChartTrendline[] | undefined;
  readonly errorBars?: ChartErrorBars | undefined;
};
export type StackedLineChartSeries = Omit<LineChartSeries, "trendlines"> & { readonly trendlines?: never };
export type AreaChartSeries = CategorySeriesBase<AreaChartPoint> & {
  readonly marker?: never;
  readonly smooth?: never;
  readonly explosion?: never;
  readonly trendlines?: readonly ChartTrendline[] | undefined;
  readonly errorBars?: ChartErrorBars | undefined;
};
export type StackedAreaChartSeries = Omit<AreaChartSeries, "trendlines"> & { readonly trendlines?: never };

export type LineChartGroup = {
  readonly kind: "line";
  readonly data: SharedCategoryData;
  readonly axes?: ChartCategoryAxisReferences | undefined;
  readonly dataLabels?:
    | false
    | ChartDataLabels<"left" | "right" | "bottom" | "top" | "center">
    | undefined;
} & (
  | { readonly stacking?: undefined; readonly series: readonly LineChartSeries[] }
  | { readonly stacking: "stacked" | "percent"; readonly series: readonly StackedLineChartSeries[] }
);

export type AreaChartGroup = {
  readonly kind: "area";
  readonly data: SharedCategoryData;
  readonly axes?: ChartCategoryAxisReferences | undefined;
  readonly dataLabels?:
    | false
    | (Omit<ChartDataLabels, "position"> & { readonly position?: never })
    | undefined;
} & (
  | { readonly stacking?: undefined; readonly series: readonly AreaChartSeries[] }
  | { readonly stacking: "stacked" | "percent"; readonly series: readonly StackedAreaChartSeries[] }
);

export type LineOrAreaChartGroup = LineChartGroup | AreaChartGroup;

