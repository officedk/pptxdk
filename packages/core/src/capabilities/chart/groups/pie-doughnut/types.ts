import type { NoAnalysisLines } from "../../analysis-lines.ts";
import type {
  CategorySeriesBase,
  ChartDataLabels,
  ChartPoint,
  SharedCategoryData,
  IndependentCategoryData,
} from "../../chart-schema-fields.ts";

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
export type IndependentCategorySeries = CircularChartSeries & {
  readonly categories: readonly string[];
};

export type PieChartGroup = NoAnalysisLines & {
  readonly varyColors?: boolean | undefined;
  readonly kind: "pie";
  readonly axes?: never;
  readonly data: SharedCategoryData;
  readonly series: readonly CircularChartSeries[];
  readonly explosion?: number | undefined;
  readonly firstSliceAngle?: number | undefined;
  readonly dataLabels?:
    | false
    | ChartDataLabels<"center" | "insideEnd" | "outsideEnd" | "bestFit">
    | undefined;
};

export type DoughnutChartGroup = NoAnalysisLines &
  (
    | {
        readonly varyColors?: boolean | undefined;
        readonly kind: "doughnut";
        readonly axes?: never;
        readonly explosion?: number | undefined;
        readonly firstSliceAngle?: number | undefined;
        readonly holeSize?: number | undefined;
        readonly data: SharedCategoryData;
        readonly series: readonly CircularChartSeries[];
        readonly dataLabels?:
          | false
          | (Omit<ChartDataLabels, "position"> & { readonly position?: never })
          | undefined;
      }
    | {
        readonly varyColors?: boolean | undefined;
        readonly kind: "doughnut";
        readonly axes?: never;
        readonly explosion?: number | undefined;
        readonly firstSliceAngle?: number | undefined;
        readonly holeSize?: number | undefined;
        readonly data: IndependentCategoryData;
        readonly series: readonly IndependentCategorySeries[];
        readonly dataLabels?:
          | false
          | (Omit<ChartDataLabels, "position"> & { readonly position?: never })
          | undefined;
      }
  );
