import type { NoAnalysisLines } from "../../analysis-lines.ts";
import type { ChartFill } from "../../chart-fill.ts";
import type {
  ScatterChartPoint,
  ScatterChartSeries,
  ScatterData,
  ScatterDataLabels,
  ChartXYAxisReferences,
} from "../../chart-schema-fields.ts";

export type BubbleChartPoint = Omit<ScatterChartPoint, "marker" | "color"> & {
  readonly color?: ChartFill | undefined;
  readonly invertIfNegative?: boolean | undefined;
  readonly marker?: never;
  readonly explosion?: never;
  readonly smooth?: never;
};
export type BubbleChartSeries = Omit<
  ScatterChartSeries,
  "points" | "color" | "marker"
> &
  BubbleChartAppearance & {
    /** Signed sizes retain their original indices alongside X and Y. */
    readonly size: readonly (number | null)[];
    readonly points?: Readonly<Record<number, BubbleChartPoint>> | undefined;
  };
type BubbleChartAppearance = Pick<
  BubbleChartPoint,
  "color" | "invertIfNegative" | "marker" | "smooth" | "explosion"
>;

export type BubbleChartGroup = NoAnalysisLines & {
  readonly kind: "bubble";
  readonly data: ScatterData;
  readonly axes?: ChartXYAxisReferences | undefined;
  readonly series: readonly BubbleChartSeries[];
  readonly bubbleScale?: number | undefined;
  readonly sizeRepresents?: "area" | "width" | undefined;
  /** Shows negative sizes as white bubbles. After a workbook edit crosses zero,
   * rebuild the chart to refresh a gradient, translucent, or unfilled point. */
  readonly showNegativeBubbles?: boolean | undefined;
  readonly varyColors?: boolean | undefined;
  readonly dataLabels?: false | ScatterDataLabels | undefined;
};
