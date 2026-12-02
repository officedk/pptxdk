import type {
  ChartAnalysisLine,
  ChartUpDownBars,
} from "../../analysis-lines.ts";
import type {
  ChartCategoryAxisReferences,
  ChartGroupData,
  ChartMarker,
  ChartDataLabels,
  ChartPoint,
  CategorySeriesBase,
} from "../../chart-schema-fields.ts";

/** A price at every category. A closed market day is null in every declared price slot. */
export type StockSeries = Pick<
  CategorySeriesBase<Pick<ChartPoint, "marker" | "dataLabels">>,
  "name" | "values" | "dataLabels" | "points"
> & {
  readonly marker?: boolean | ChartMarker | undefined;
};

/** Native stock series follow open (when present), high, low and close regardless of property order. */
export type StockChartGroup = {
  readonly kind: "stock";
  readonly series?: never;
  readonly seriesLines?: never;
  readonly varyColors?: never;
  readonly data: ChartGroupData;
  readonly axes?: ChartCategoryAxisReferences | undefined;
  readonly high: StockSeries;
  readonly low: StockSeries;
  readonly close: StockSeries;
  readonly dropLines?: ChartAnalysisLine | undefined;
  readonly hiLowLines?: ChartAnalysisLine | undefined;
  readonly dataLabels?:
    | false
    | ChartDataLabels<"left" | "right" | "bottom" | "top" | "center">
    | undefined;
} & (
  | { readonly open?: never; readonly upDownBars?: never }
  | {
      readonly open: StockSeries;
      readonly upDownBars?: boolean | ChartUpDownBars | undefined;
    }
);
