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
