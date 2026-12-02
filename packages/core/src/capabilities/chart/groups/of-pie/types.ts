import type { ChartFill } from "../../chart-fill.ts";
import type { ChartLine, ChartDataLabelOverride } from "../../chart-schema-fields.ts";
import type { NoAnalysisLines, ChartAnalysisLine } from "../../analysis-lines.ts";
import type { CircularChartSeries } from "../../circular-series.ts";
import type { ChartDataLabels, SharedCategoryData } from "../../chart-schema-fields.ts";

/** Position counts from the end. Thresholds are exclusive; percentages use the whole series. */
export type OfPieSplit =
  | { readonly kind: "auto" }
  | { readonly kind: "position"; readonly count: number }
  | { readonly kind: "value" | "percent"; readonly threshold: number }
  | { readonly kind: "custom"; readonly indices: readonly number[] };

export type OfPieSummarySlice = {
  /** Custom display text for the aggregate slice. Point-label settings control its placement and appearance. */
  readonly label?: string | undefined;
  readonly fill?: ChartFill | undefined;
  readonly border?: ChartLine | undefined;
  readonly dataLabels?: false | ChartDataLabelOverride | undefined;
};

type OfPieOptions = Omit<NoAnalysisLines, "seriesLines"> & {
  readonly axes?: never;
  readonly data: SharedCategoryData;
  readonly series: readonly [CircularChartSeries];
  readonly summarySlice?: OfPieSummarySlice | undefined;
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
