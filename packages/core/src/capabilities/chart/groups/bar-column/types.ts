import type {
  ChartAnalysisLine,
  NoAnalysisLines,
} from "../../analysis-lines.ts";
import type {
  CategorySeriesBase,
  ChartErrorBars,
  ChartTrendline,
  ChartDataLabels,
  ChartPoint,
  ChartGroupData,
  ChartCategoryAxisReferences,
} from "../../chart-schema-fields.ts";

export type BarColumnChartPoint = Omit<ChartPoint, "marker" | "explosion"> & {
  readonly invertIfNegative?: boolean | undefined;
  readonly marker?: never;
  readonly explosion?: never;
};
export type BarColumnChartSeries = CategorySeriesBase<BarColumnChartPoint> & {
  readonly invertIfNegative?: boolean | undefined;
  readonly marker?: never;
  readonly smooth?: never;
  readonly explosion?: never;
  readonly trendlines?: readonly ChartTrendline[] | undefined;
  readonly errorBars?: ChartErrorBars | undefined;
};
export type StackedBarColumnChartSeries = Omit<
  BarColumnChartSeries,
  "trendlines"
> & { readonly trendlines?: never };

export type ColumnOrBarChartGroup = Omit<NoAnalysisLines, "seriesLines"> &
  (
    | {
        readonly varyColors?: boolean | undefined;
        readonly kind: "column" | "bar";
        readonly data: ChartGroupData;
        readonly series: readonly BarColumnChartSeries[];
        readonly axes?: ChartCategoryAxisReferences | undefined;
        readonly gapWidth?: number | undefined;
        readonly overlap?: number | undefined;
        readonly seriesLines?: never;
        readonly stacking?: undefined;
        readonly dataLabels?:
          | false
          | ChartDataLabels<
              "center" | "insideEnd" | "insideBase" | "outsideEnd"
            >
          | undefined;
      }
    | {
        readonly varyColors?: boolean | undefined;
        readonly kind: "column" | "bar";
        readonly data: ChartGroupData;
        readonly series: readonly StackedBarColumnChartSeries[];
        readonly axes?: ChartCategoryAxisReferences | undefined;
        readonly gapWidth?: number | undefined;
        readonly overlap?: number | undefined;
        readonly seriesLines?: ChartAnalysisLine | undefined;
        readonly stacking: "stacked" | "percent";
        readonly dataLabels?:
          | false
          | ChartDataLabels<"center" | "insideEnd" | "insideBase">
          | undefined;
      }
  );
