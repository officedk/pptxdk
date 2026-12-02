import type { ColorValue } from "#/kernel/capability.ts";

import type { NoAnalysisLines } from "../../analysis-lines.ts";
import type {
  ChartPoint,
  ChartMarker,
  ChartDataLabels,
  CategorySeriesBase,
  SharedCategoryData,
  ChartCategoryAxisReferences,
  ChartCategoryAxis,
  ChartValueAxis,
} from "../../chart-schema-fields.ts";

type PolarAxis<Axis> = Omit<
  Axis,
  "position" | "crosses" | "crossesAt" | "crossBetween"
> & {
  readonly position?: never;
  readonly crosses?: never;
  readonly crossesAt?: never;
  readonly crossBetween?: never;
};
export type PolarCategoryAxis = PolarAxis<ChartCategoryAxis>;
export type PolarValueAxis = PolarAxis<ChartValueAxis>;

export type RadarChartPoint = Omit<
  ChartPoint,
  "explosion" | "invertIfNegative" | "color"
> & {
  readonly explosion?: never;
  readonly invertIfNegative?: never;
  readonly color?: ColorValue | undefined;
};
export type FilledRadarChartPoint = Omit<RadarChartPoint, "color" | "marker"> &
  Pick<ChartPoint, "color"> & { readonly marker?: never };
type RadarSeries<Point> = CategorySeriesBase<Point> & {
  readonly trendlines?: never;
  readonly errorBars?: never;
  readonly smooth?: never;
  readonly explosion?: never;
  readonly invertIfNegative?: never;
};
export type RadarChartSeries = Omit<RadarSeries<RadarChartPoint>, "color"> & {
  readonly color?: ColorValue | undefined;
  readonly marker?: boolean | ChartMarker | undefined;
};
export type FilledRadarChartSeries = RadarSeries<FilledRadarChartPoint> & {
  readonly marker?: never;
};

export type RadarChartGroup = NoAnalysisLines & {
  readonly kind: "radar";
  readonly axes?: ChartCategoryAxisReferences | undefined;
  readonly data: SharedCategoryData;
  readonly dataLabels?: false | ChartDataLabels<never> | undefined;
  readonly varyColors?: boolean | undefined;
} & (
    | {
        readonly filled?: false | undefined;
        readonly markers?: boolean | undefined;
        readonly series: readonly RadarChartSeries[];
      }
    | {
        readonly filled: true;
        readonly markers?: never;
        readonly series: readonly FilledRadarChartSeries[];
      }
  );
