import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  consumeSubtree,
  readIntVal,
  readBubbleHighlight,
  type ChartImportContext,
  type NativeChartTextStyle,
  cascadeChartStyle,
  readNumericDataSource,
  readSeriesName,
  type ImportedDataLabelsResult,
  readDataLabelsElement,
  readEffectivePointLabels,
  readSeriesTrendlines,
  readSingleErrorBars,
  readSeriesDataLabelRange,
  reportInvalidGroupPointLabelIndexes,
  readGroupHeader,
  type GroupImportAxes,
  trimSeriesPointsToLength,
  alignCustomErrorBars,
  filterValidTrendlines,
} from "./chart-import-fields.ts";
import type {
  ChartPoint,
  ChartErrorBars,
  ChartTrendline,
  ScatterDataLabelOverride,
  ScatterDataLabels,
  ScatterErrorBars,
} from "./chart-schema-fields.ts";

type XYPoint = Omit<ChartPoint, "dataLabels"> & {
  dataLabels?: false | ScatterDataLabelOverride | undefined;
};
type XYData = { x: readonly (number | null)[]; y: readonly (number | null)[] };
export function readNumericVector(series: XmlElementCursor, key: string) {
  const source = series.child(C_NS, key);
  return source === undefined ? [] : readNumericDataSource(source);
}
export function alignNumericVector(
  values: readonly (number | null)[],
  length: number,
) {
  return values.length === length
    ? values
    : [...values, ...Array<null>(length - values.length).fill(null)];
}
function readXYErrorBars(
  serCursor: XmlElementCursor,
  pointCount: number,
  ctx: ChartImportContext,
): ScatterErrorBars | undefined {
  const nodes = serCursor.children(C_NS, "errBars");
  if (nodes.length === 0) return undefined;
  let x: ChartErrorBars | undefined;
  let y: ChartErrorBars | undefined;
  for (const node of nodes) {
    const parsed = readSingleErrorBars(node, pointCount, ctx);
    if (parsed.bars === undefined) continue;
    if (parsed.direction === "x" && x === undefined) x = parsed.bars;
    else if (parsed.direction === "y" && y === undefined) y = parsed.bars;
  }
  if (x === undefined && y === undefined) return undefined;
  return {
    ...(x === undefined ? {} : { x }),
    ...(y === undefined ? {} : { y }),
  };
}

type XYStyleReader<Point> = (
  host: XmlElementCursor,
  parent?: { style: Point; seriesIndex: number; pointIndex: number },
) => Point;

function readXYSeries<Point extends XYPoint, Data extends XYData>(
  serCursor: XmlElementCursor,
  kind: "bubble" | "scatter",
  readStyle: XYStyleReader<Point>,
  readData: (series: XmlElementCursor) => Data,
  fallbackIndex: number,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  chartStyle: NativeChartTextStyle | undefined,
  groupLabels: ImportedDataLabelsResult | undefined,
  ctx: ChartImportContext,
) {
  const idx = readIntVal(serCursor.child(C_NS, "idx")) ?? fallbackIndex;
  const order = readIntVal(serCursor.child(C_NS, "order")) ?? idx;
  const nativeName = readSeriesName(serCursor.child(C_NS, "tx"));
  const name = nativeName?.trim() ? nativeName : `Series ${fallbackIndex + 1}`;

  if (kind === "bubble") readBubbleHighlight(serCursor, ctx);
  const style = readStyle(serCursor);
  const pointsRecord: Record<number, XYPoint> = {};
  for (const dPt of serCursor.children(C_NS, "dPt")) {
    readBubbleHighlight(dPt, ctx);
    const pointIdx = readIntVal(dPt.child(C_NS, "idx"));
    const pointStyle = readStyle(dPt, {
      style,
      seriesIndex: idx,
      pointIndex: pointIdx ?? 0,
    });
    consumeSubtree(dPt);
    if (
      pointIdx !== undefined &&
      pointIdx >= 0 &&
      Object.keys(pointStyle).length > 0
    ) {
      pointsRecord[pointIdx] = { ...pointStyle };
    }
  }

  const dLblsCursor = serCursor.child(C_NS, "dLbls");
  const dLblsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          kind,
          false,
          inheritedChartStyle,
          ctx,
          groupLabels,
        );

  const vectors = readData(serCursor);
  const { x, y } = vectors;
  const fitPoints = x.flatMap((xv, pointIdx) => {
    const yv = y[pointIdx];
    return xv === null ||
      yv === undefined ||
      yv === null ||
      !Number.isFinite(xv) ||
      !Number.isFinite(yv)
      ? []
      : [{ x: xv, y: yv }];
  });
  const trendlines = readSeriesTrendlines(
    serCursor,
    kind,
    undefined,
    x.length,
    fitPoints,
    chartStyle,
    ctx,
  );
  const errorBars = readXYErrorBars(serCursor, x.length, ctx);

  const datalabelsRange = readSeriesDataLabelRange(serCursor, ctx);
  for (const [index, dataLabels] of readEffectivePointLabels(
    kind,
    groupLabels,
    dLblsResult,
    x.length,
    inheritedChartStyle,
    serCursor.xpath,
    (index) => ({
      seriesName: name,
      xValue: x[index],
      value: y[index],
      cellRange: datalabelsRange?.values[index],
    }),
    ctx,
  )) {
    pointsRecord[index] = {
      ...pointsRecord[index],
      dataLabels: dataLabels as false | ScatterDataLabelOverride,
    };
  }
  const seriesDataLabels = dLblsResult?.dataLabels;
  return {
    order,
    series: {
      name,
      ...vectors,
      ...style,
      ...(seriesDataLabels === undefined
        ? {}
        : { dataLabels: seriesDataLabels as false | ScatterDataLabels }),
      ...(Object.keys(pointsRecord).length === 0
        ? {}
        : { points: pointsRecord }),
      ...(trendlines === undefined ? {} : { trendlines }),
      ...(errorBars === undefined ? {} : { errorBars }),
    },
  };
}

export function readXYGroup<Point extends XYPoint, Data extends XYData>(
  groupCursor: XmlElementCursor,
  kind: "bubble" | "scatter",
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
  readStyle: XYStyleReader<Point>,
  readData: (series: XmlElementCursor) => Data,
) {
  const dLblsCursor = groupCursor.child(C_NS, "dLbls");
  const groupLabelsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          kind,
          true,
          inheritedChartStyle,
          ctx,
        );
  const groupLabels = groupLabelsResult?.dataLabels;
  const seriesBaseStyle = cascadeChartStyle(
    inheritedChartStyle,
    groupLabelsResult?.style,
  );

  const rawEntries = groupCursor
    .children(C_NS, "ser")
    .map((ser, idx) =>
      readXYSeries(
        ser,
        kind,
        readStyle,
        readData,
        idx,
        seriesBaseStyle,
        inheritedChartStyle,
        groupLabelsResult,
        ctx,
      ),
    )
    .toSorted((a, b) => a.order - b.order);
  const rawSeries = rawEntries.map((entry) => entry.series);
  reportInvalidGroupPointLabelIndexes(
    dLblsCursor,
    rawSeries.reduce((max, series) => Math.max(max, series.x.length), 0),
    ctx.location,
    ctx.diagnostics,
  );

  return {
    ...readGroupHeader(groupCursor),
    series: rawSeries,
    ...(groupLabels === undefined
      ? {}
      : { dataLabels: groupLabels as false | ScatterDataLabels }),
  };
}

export function xyAxes(
  axisIds: readonly (number | undefined)[],
  { axisNameById }: GroupImportAxes,
) {
  const [xId, yId] = axisIds;
  const x = xId === undefined ? undefined : axisNameById.get(xId);
  const y = yId === undefined ? undefined : axisNameById.get(yId);
  return x !== undefined && y !== undefined && x !== y ? { x, y } : undefined;
}

export function normalizeXYSeries<
  Point,
  S extends {
    x: XYData["x"];
    y: XYData["y"];
    points?: Readonly<Record<number, Point>> | undefined;
    trendlines?: readonly ChartTrendline[] | undefined;
    errorBars?: ScatterErrorBars | undefined;
  },
>(item: S, { chartLocation, diagnostics }: GroupImportAxes) {
  const { points, trendlines, errorBars, ...rest } = item;
  const trimmedPoints = trimSeriesPointsToLength(
    points,
    item.x.length,
    chartLocation,
    diagnostics,
  );
  const trimmedTrendlines = filterValidTrendlines(trendlines, item.x.length);
  const x = alignCustomErrorBars(errorBars?.x, item.x.length);
  const y = alignCustomErrorBars(errorBars?.y, item.y.length);
  return {
    ...rest,
    ...(trimmedPoints === undefined ? {} : { points: trimmedPoints }),
    ...(trimmedTrendlines === undefined
      ? {}
      : { trendlines: trimmedTrendlines }),
    ...(x === undefined && y === undefined
      ? {}
      : {
          errorBars: {
            ...(x === undefined ? {} : { x }),
            ...(y === undefined ? {} : { y }),
          },
        }),
  };
}
