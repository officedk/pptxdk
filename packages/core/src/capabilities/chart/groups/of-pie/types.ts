import type { NoAnalysisLines, ChartAnalysisLine } from "../../analysis-lines.ts";
import type { CircularChartSeries } from "../../circular-series.ts";
import type { ChartDataLabels, SharedCategoryData } from "../../chart-schema-fields.ts";

/** Position counts from the end. Thresholds are exclusive; percentages use the whole series. */
export type OfPieSplit =
  | { readonly kind: "auto" }
  | { readonly kind: "position"; readonly count: number }
  | { readonly kind: "value" | "percent"; readonly threshold: number }
  | { readonly kind: "custom"; readonly indices: readonly number[] };

type OfPieOptions = Omit<NoAnalysisLines, "seriesLines"> & {
  readonly axes?: never;
  readonly data: SharedCategoryData;
  readonly series: readonly [CircularChartSeries];
  readonly split?: OfPieSplit | undefined;
  readonly secondPlotSize?: number | undefined;
  readonly gapWidth?: number | undefined;
  readonly seriesLines?: ChartAnalysisLine | undefined;
  readonly varyColors?: boolean | undefined;
  readonly explosion?: number | undefined;
  readonly dataLabels?: false | ChartDataLabels<"center" | "insideEnd" | "outsideEnd" | "bestFit"> | undefined;
};
export type PieOfPieChartGroup = OfPieOptions & { readonly kind: "pieOfPie" };
export type BarOfPieChartGroup = OfPieOptions & { readonly kind: "barOfPie" };
