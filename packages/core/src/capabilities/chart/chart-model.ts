import type { TextStyle } from "#/capabilities/shared/text-service.ts";
import type {
  CapabilityLayoutContract,
  LayoutStyle,
  LinkTarget,
  MorphKey,
} from "#/kernel/capability.ts";

import { chartTextStyleKeys as chartTextStyleKeyList } from "./chart-schemas.ts";
import type {
  ChartAnalysisLine,
  OfPieSplit,
  OfPieSummarySlice,
  ChartAxisCrossing,
  ChartAxisPosition,
  ChartDateAxis,
  ChartCategoryAxis,
  ChartLegendConfig,
  ChartLegendPosition,
  ChartDataLabelSettings,
  ChartDisplayBlanksAs,
  ChartProps,
  ColumnOrBarChartGroup,
  LineOrAreaChartGroup,
  StockChartGroup,
  RadarChartGroup,
  PieChartGroup,
  ChartTitle,
  ChartValueAxis,
  IndependentCategoryData,
  BubbleChartGroup,
  BubbleChartSeries,
  ScatterChartSeries,
  ScatterData,
  ScatterLine,
  SharedCategoryData,
} from "./chart-types.ts";
import { isCircularGroup } from "./circular-kind.ts";

export const chartTextStyleKeys: string[] = [...chartTextStyleKeyList];

export function textOnlyChartStyle(value: unknown): TextStyle | undefined {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    return undefined;
  }
  const record = value as Record<string, unknown>;
  return Object.fromEntries(
    chartTextStyleKeys.flatMap((key) =>
      record[key] === undefined ? [] : [[key, record[key]]],
    ),
  );
}

export type CategorySeries = (
  | ColumnOrBarChartGroup
  | LineOrAreaChartGroup
  | RadarChartGroup
  | PieChartGroup
)["series"][number];

export type ParsedChartSeries = CategorySeries & {
  /** Resolved ordered category domain: the shared group domain or this ring's own. */
  readonly categories: readonly string[];
  readonly groupIndex: number;
  readonly groupSeriesIndex: number;
  /** Derived once from group order and group-local series order. */
  readonly seriesIndex: number;
};

export type ParsedScatterSeries = ScatterChartSeries & {
  readonly groupIndex: number;
  readonly groupSeriesIndex: number;
  /** Derived once from group order and group-local series order. */
  readonly seriesIndex: number;
};

/** Native c:crosses/crossesAt on this axis; positions this axis in its crossAx partner domain. */
export type ParsedAxisCrossing =
  | { readonly kind: "crosses"; readonly value: ChartAxisCrossing }
  | { readonly kind: "crossesAt"; readonly value: number };

export type ParsedCategoryAxis = {
  readonly kind: "category";
  readonly name: string;
  readonly id: number;
  readonly crossAxisId: number;
  /** Physical direction derived from every group reference to this axis. */
  readonly direction: "horizontal" | "vertical";
  /** Nominal axPos side; interior/autoZero crossings may not resolve to an edge. */
  readonly position: ChartAxisPosition;
  /** Effective native crossing control; explicit author values are preserved. */
  readonly crossing: ParsedAxisCrossing;
  /** Materialized default rotation for vertical axis titles (-90 deg); undefined for horizontal. */
  readonly titleRotationDegrees?: -90 | 90;
  readonly spec: ChartCategoryAxis | ChartDateAxis;
};

export type ParsedValueAxis = {
  readonly kind: "value";
  readonly name: string;
  readonly id: number;
  readonly crossAxisId: number;
  /** Physical direction derived from every group reference to this axis. */
  readonly direction: "horizontal" | "vertical";
  /** Nominal axPos side; interior/autoZero crossings may not resolve to an edge. */
  readonly position: ChartAxisPosition;
  /** Effective native crossing control; explicit author values are preserved. */
  readonly crossing: ParsedAxisCrossing;
  /** Materialized default rotation for vertical axis titles (-90 deg); undefined for horizontal. */
  readonly titleRotationDegrees?: -90 | 90;
  readonly spec: ChartValueAxis;
};

export type ParsedChartAxis = ParsedCategoryAxis | ParsedValueAxis;

export type ResolvedCartesianAxes = {
  readonly category: ParsedCategoryAxis;
  readonly value: ParsedValueAxis;
};

export type ResolvedScatterAxes = {
  readonly x: ParsedValueAxis;
  readonly y: ParsedValueAxis;
};

type ParsedGroupBase = {
  readonly varyColors?: boolean | undefined;
  readonly dataLabels?: false | ChartDataLabelSettings;
};

export type ParsedColumnOrBarGroup = ParsedGroupBase & {
  readonly seriesLines?: ColumnOrBarChartGroup["seriesLines"];
  readonly kind: "column" | "bar";
  readonly data: SharedCategoryData;
  readonly series: readonly ParsedChartSeries[];
  readonly axes: ResolvedCartesianAxes;
  readonly stacking: "clustered" | "stacked" | "percent";
  readonly gapWidth: number;
  readonly overlap?: number;
};

export type ParsedLineGroup = ParsedGroupBase &
  Pick<
    Extract<LineOrAreaChartGroup, { kind: "line" }>,
    "dropLines" | "hiLowLines" | "upDownBars"
  > & {
    readonly kind: "line";
    readonly data: SharedCategoryData;
    readonly series: readonly ParsedChartSeries[];
    readonly axes: ResolvedCartesianAxes;
    readonly stacking: "standard" | "stacked" | "percent";
  };

export type ParsedAreaGroup = ParsedGroupBase &
  Pick<LineOrAreaChartGroup, "dropLines"> & {
    readonly kind: "area";
    readonly data: SharedCategoryData;
    readonly series: readonly ParsedChartSeries[];
    readonly axes: ResolvedCartesianAxes;
    readonly stacking: "standard" | "stacked" | "percent";
  };

export type ParsedPieGroup = ParsedGroupBase & {
  readonly kind: "pie";
  readonly data: SharedCategoryData;
  readonly series: readonly [ParsedChartSeries];
  readonly firstSliceAngle: number;
  readonly explosion?: number;
};

export type ParsedOfPieGroup = ParsedGroupBase & {
  readonly kind: "pieOfPie" | "barOfPie";
  readonly data: SharedCategoryData;
  readonly series: readonly [ParsedChartSeries];
  readonly summarySlice?: OfPieSummarySlice | undefined;
  readonly split: OfPieSplit;
  readonly secondPlotSize: number;
  readonly gapWidth: number;
  readonly seriesLines: ChartAnalysisLine;
  readonly explosion?: number;
};

export type ParsedDoughnutGroup = ParsedGroupBase & {
  readonly kind: "doughnut";
  readonly data: SharedCategoryData | IndependentCategoryData;
  readonly series: readonly ParsedChartSeries[];
  readonly firstSliceAngle: number;
  readonly holeSize: number;
  readonly explosion?: number;
};

export type ParsedScatterGroup = ParsedGroupBase & {
  readonly kind: "scatter";
  readonly data: ScatterData;
  readonly series: readonly ParsedScatterSeries[];
  readonly axes: ResolvedScatterAxes;
  readonly line: ScatterLine;
  readonly markers: boolean;
};

export type ParsedStockGroup = ParsedGroupBase &
  Pick<StockChartGroup, "dropLines" | "hiLowLines" | "upDownBars"> & {
    readonly kind: "stock";
    readonly series: readonly ParsedChartSeries[];
    readonly axes: ResolvedCartesianAxes;
    readonly data: SharedCategoryData;
  };

export type ParsedRadarGroup = ParsedGroupBase & {
  readonly kind: "radar";
  readonly filled: boolean;
  readonly markers: boolean;
  readonly data: SharedCategoryData;
  readonly series: readonly ParsedChartSeries[];
  readonly axes: ResolvedCartesianAxes;
};

export type ParsedBubbleSeries = BubbleChartSeries &
  Pick<ParsedScatterSeries, "groupIndex" | "groupSeriesIndex" | "seriesIndex">;
export type ParsedBubbleGroup = Omit<BubbleChartGroup, "axes" | "series"> & {
  readonly axes: ResolvedScatterAxes;
  readonly series: readonly ParsedBubbleSeries[];
};

export type ParsedChartGroup =
  | ParsedBubbleGroup
  | ParsedColumnOrBarGroup
  | ParsedLineGroup
  | ParsedAreaGroup
  | ParsedOfPieGroup
  | ParsedPieGroup
  | ParsedDoughnutGroup
  | ParsedStockGroup
  | ParsedRadarGroup
  | ParsedScatterGroup;

/** Desktop editors vary points of axis charts only for a single series in the whole chart. */
export function variesAxisChartPoints(
  group: ParsedChartGroup,
  totalSeries: number,
): boolean {
  return (
    group.varyColors === true &&
    totalSeries === 1 &&
    !isCircularGroup(group) &&
    group.kind !== "area" &&
    group.kind !== "stock" &&
    !(group.kind === "radar" && group.filled)
  );
}

export type ParsedChart = {
  readonly name?: string;
  readonly morphKey?: MorphKey;
  readonly link?: LinkTarget;
  readonly declaredX?: number;
  readonly declaredY?: number;
  readonly declaredWidth?: number;
  readonly declaredHeight?: number;
  readonly axes: readonly ParsedChartAxis[];
  readonly hasExplicitAxes: boolean;
  readonly themeOverride?: NonNullable<ChartProps["themeOverride"]>;
  readonly colorMapOverride?: NonNullable<ChartProps["colorMapOverride"]>;
  readonly groups: readonly ParsedChartGroup[];
  /** Flattened series view with the same objects owned by their groups. */
  readonly series: readonly (
    | ParsedChartSeries
    | ParsedScatterSeries
    | ParsedBubbleSeries
  )[];
  /** Labels of the first category group; each group keeps its own domain. */
  readonly categories: readonly string[];
  /** Largest category point count across category series; scatter groups contribute zero. */
  readonly categoryCount: number;
  readonly title?: ChartTitle;
  readonly displayBlanksAs?: ChartDisplayBlanksAs;
  readonly legend?: ChartLegendConfig & {
    readonly position: ChartLegendPosition;
  };
  readonly dataTable?: Exclude<ChartProps["dataTable"], boolean | undefined>;
  readonly plotArea?: ChartProps["plotArea"];
  readonly style?: TextStyle & LayoutStyle;
  readonly contract: CapabilityLayoutContract;
};
