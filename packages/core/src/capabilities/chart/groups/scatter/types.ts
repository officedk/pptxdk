import type { NoAnalysisLines } from "../../analysis-lines.ts";
import type {
  ScatterChartPoint,
  ScatterChartSeries,
  ScatterData,
  ScatterDataLabels,
  ChartXYAxisReferences,
} from "../../chart-schema-fields.ts";

export type MarkerScatterPoint = Omit<ScatterChartPoint, "line"> & {
  readonly line?: never;
};
export type LineScatterPoint = Omit<ScatterChartPoint, "marker"> & {
  readonly marker?: never;
};
export type MarkerScatterSeries = Omit<
  ScatterChartSeries,
  "line" | "points"
> & {
  readonly line?: never;
  readonly points?: Readonly<Record<number, MarkerScatterPoint>> | undefined;
};
export type LineScatterSeries = Omit<
  ScatterChartSeries,
  "marker" | "points"
> & {
  readonly marker?: never;
  readonly points?: Readonly<Record<number, LineScatterPoint>> | undefined;
};

export type ScatterChartGroup = NoAnalysisLines & {
  readonly varyColors?: boolean | undefined;
  readonly kind: "scatter";
  readonly data: ScatterData;
  readonly axes?: ChartXYAxisReferences | undefined;
  readonly dataLabels?: false | ScatterDataLabels | undefined;
} & (
    | {
        readonly line?: false | undefined;
        readonly markers?: true | undefined;
        readonly series: readonly MarkerScatterSeries[];
      }
    | {
        readonly line: "smooth" | "straight";
        readonly markers: false;
        readonly series: readonly LineScatterSeries[];
      }
    | {
        readonly line: "smooth" | "straight";
        readonly markers?: true | undefined;
        readonly series: readonly ScatterChartSeries[];
      }
  );
