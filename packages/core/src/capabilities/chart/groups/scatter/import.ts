import { z } from "zod";

import { C_NS, XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  consumeSubtree,
  readIntVal,
  readChartSpPr,
  readSeriesSpPr,
  type ChartImportContext,
  type NativeChartTextStyle,
  cascadeChartStyle,
  readNumericDataSource,
  readSeriesName,
  readMarkerElement,
  type ImportedDataLabelsResult,
  readDataLabelsElement,
  readEffectivePointLabels,
  readSeriesTrendlines,
  readSingleErrorBars,
  readSeriesDataLabelRange,
  reportInvalidGroupPointLabelIndexes,
  trimSeriesPointsToLength,
  alignCustomErrorBars,
  filterValidTrendlines,
  type GroupImportAxes,
  readGroupHeader,
} from "../../chart-import-fields.ts";
import {
  type ChartErrorBars,
  type ScatterChartPoint,
  type ScatterChartSeries,
  type ScatterDataLabels,
  type ScatterErrorBars,
  type ScatterLine,
} from "../../chart-schemas.ts";

const ScatterStyleSchema = z.object({
  val: z.enum([
    "none",
    "line",
    "lineMarker",
    "marker",
    "smooth",
    "smoothMarker",
  ]),
});
function readScatterErrorBars(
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

function readScatterSeries(
  serCursor: XmlElementCursor,
  groupLine: ScatterLine | undefined,
  groupMarkers: boolean,
  fallbackIndex: number,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  chartStyle: NativeChartTextStyle | undefined,
  groupLabels: ImportedDataLabelsResult | undefined,
  ctx: ChartImportContext,
): {
  readonly order: number;
  readonly series: ScatterChartSeries;
} {
  const idx = readIntVal(serCursor.child(C_NS, "idx")) ?? fallbackIndex;
  const order = readIntVal(serCursor.child(C_NS, "order")) ?? idx;
  const nativeName = readSeriesName(serCursor.child(C_NS, "tx"));
  const name = nativeName?.trim() ? nativeName : `Series ${fallbackIndex + 1}`;

  const spPr = readChartSpPr(serCursor, ctx);
  const showLine = groupLine !== undefined && groupLine !== false;
  const spStyle = spPr === undefined ? {} : readSeriesSpPr(spPr, !showLine);

  const markerCursor = serCursor.child(C_NS, "marker");
  const rawMarker =
    markerCursor === undefined
      ? undefined
      : readMarkerElement(markerCursor, ctx);
  const marker = !groupMarkers ? undefined : rawMarker;

  const pointsRecord: Record<number, ScatterChartPoint> = {};
  for (const dPt of serCursor.children(C_NS, "dPt")) {
    const pointIdx = readIntVal(dPt.child(C_NS, "idx"));
    const pMarkerCursor = dPt.child(C_NS, "marker");
    const rawPMarker =
      pMarkerCursor === undefined
        ? undefined
        : readMarkerElement(pMarkerCursor, ctx);
    const pMarker = !groupMarkers ? undefined : rawPMarker;
    const pSpPr = readChartSpPr(dPt, ctx);
    const pStyle = pSpPr === undefined ? {} : readSeriesSpPr(pSpPr, false);
    consumeSubtree(dPt);
    if (pointIdx !== undefined && pointIdx >= 0) {
      if (
        pStyle.color !== undefined ||
        pStyle.line !== undefined ||
        pMarker !== undefined
      ) {
        pointsRecord[pointIdx] = {
          ...(pStyle.color === undefined ? {} : { color: pStyle.color }),
          ...(pStyle.line === undefined ? {} : { line: pStyle.line }),
          ...(pMarker === undefined ? {} : { marker: pMarker }),
        };
      }
    }
  }

  const dLblsCursor = serCursor.child(C_NS, "dLbls");
  const dLblsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          "scatter",
          false,
          inheritedChartStyle,
          ctx,
          groupLabels,
        );

  const xCursor = serCursor.child(C_NS, "xVal");
  const yCursor = serCursor.child(C_NS, "yVal");
  let x = xCursor === undefined ? [] : readNumericDataSource(xCursor);
  let y = yCursor === undefined ? [] : readNumericDataSource(yCursor);
  if (x.length !== y.length) {
    const maxLen = Math.max(x.length, y.length);
    if (x.length < maxLen) {
      x = [...x, ...Array.from<null>({ length: maxLen - x.length }).fill(null)];
    }
    if (y.length < maxLen) {
      y = [...y, ...Array.from<null>({ length: maxLen - y.length }).fill(null)];
    }
  }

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
    "scatter",
    undefined,
    x.length,
    fitPoints,
    chartStyle,
    ctx,
  );
  const errorBars = readScatterErrorBars(serCursor, x.length, ctx);

  const smoothCursor = serCursor.child(C_NS, "smooth");
  if (smoothCursor !== undefined) consumeSubtree(smoothCursor);

  const datalabelsRange = readSeriesDataLabelRange(serCursor, ctx);
  for (const [index, dataLabels] of readEffectivePointLabels(
    "scatter",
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
      dataLabels: dataLabels as false | ScatterDataLabels,
    };
  }
  const normalizedPoints: Record<number, ScatterChartPoint> = {};
  for (const [key, pt] of Object.entries(pointsRecord)) {
    const numKey = Number(key);
    if (numKey >= 0 && Number.isSafeInteger(numKey)) {
      normalizedPoints[numKey] = pt;
    }
  }

  const seriesDataLabels = dLblsResult?.dataLabels;
  return {
    order,
    series: {
      name,
      x,
      y,
      ...(spStyle.color === undefined ? {} : { color: spStyle.color }),
      ...(spStyle.line === undefined ? {} : { line: spStyle.line }),
      ...(seriesDataLabels === undefined
        ? {}
        : { dataLabels: seriesDataLabels as false | ScatterDataLabels }),
      ...(marker === undefined ? {} : { marker }),
      ...(Object.keys(normalizedPoints).length === 0
        ? {}
        : { points: normalizedPoints }),
      ...(trendlines === undefined ? {} : { trendlines }),
      ...(errorBars === undefined ? {} : { errorBars }),
    },
  };
}

export function readScatterGroup(
  groupCursor: XmlElementCursor,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  const styleCursor = groupCursor.child(C_NS, "scatterStyle");
  const parsedStyle = ScatterStyleSchema.safeParse(
    styleCursor?.attrsObject(["val"]) ?? {},
  );
  const styleVal = parsedStyle.success ? parsedStyle.data.val : "lineMarker";
  let line: ScatterLine | undefined;
  let markers = true;
  if (styleVal === "marker") {
    line = false;
    markers = true;
  } else if (styleVal === "line") {
    line = "straight";
    markers = false;
  } else if (styleVal === "lineMarker") {
    line = "straight";
    markers = true;
  } else if (styleVal === "smooth") {
    line = "smooth";
    markers = false;
  } else if (styleVal === "smoothMarker") {
    line = "smooth";
    markers = true;
  }

  const dLblsCursor = groupCursor.child(C_NS, "dLbls");
  const groupLabelsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          "scatter",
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
      readScatterSeries(
        ser,
        line,
        markers,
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
    kind: "scatter" as const,
    series: rawSeries,
    markers,
    ...(line === undefined ? {} : { line }),
    ...(groupLabels === undefined
      ? {}
      : { dataLabels: groupLabels as false | ScatterDataLabels }),
  };
}

export function buildScatterGroup(
  group: ReturnType<typeof readScatterGroup>,
  { axisNameById, chartLocation, diagnostics }: GroupImportAxes,
) {
  const [xId, yId] = group.axisIds;
  const xName = xId === undefined ? undefined : axisNameById.get(xId);
  const yName = yId === undefined ? undefined : axisNameById.get(yId);
  const scatterShowLine = group.line !== undefined && group.line !== false;
  const scatterMarkers = scatterShowLine ? group.markers : true;
  const sanitizedScatterSeries = group.series
    .map((item) => {
      const trimmedPoints = trimSeriesPointsToLength(
        item.points,
        item.x.length,
        chartLocation,
        diagnostics,
      );
      const trimmedTrendlines = filterValidTrendlines(
        item.trendlines,
        item.x.length,
      );
      const xErr = alignCustomErrorBars(item.errorBars?.x, item.x.length);
      const yErr = alignCustomErrorBars(item.errorBars?.y, item.y.length);
      const errorBars =
        xErr !== undefined || yErr !== undefined
          ? {
              ...(xErr === undefined ? {} : { x: xErr }),
              ...(yErr === undefined ? {} : { y: yErr }),
            }
          : undefined;
      return {
        ...item,
        ...(trimmedPoints === undefined
          ? { points: undefined }
          : { points: trimmedPoints }),
        ...(trimmedTrendlines === undefined
          ? { trendlines: undefined }
          : { trendlines: trimmedTrendlines }),
        ...(errorBars === undefined ? { errorBars: undefined } : { errorBars }),
      };
    })
    .map((item) => {
      const { points: pt, trendlines: tl, errorBars: eb, ...rest } = item;
      return {
        ...rest,
        ...(pt === undefined ? {} : { points: pt }),
        ...(tl === undefined ? {} : { trendlines: tl }),
        ...(eb === undefined ? {} : { errorBars: eb }),
      };
    });
  return {
    ...(group.varyColors === undefined ? {} : { varyColors: group.varyColors }),
    kind: "scatter",
    data: { kind: "xy" },
    series: sanitizedScatterSeries,
    ...(xName !== undefined && yName !== undefined && xName !== yName
      ? { axes: { x: xName, y: yName } }
      : {}),
    ...(group.line === undefined ? {} : { line: group.line }),
    markers: scatterMarkers,
    ...(group.dataLabels === undefined
      ? {}
      : { dataLabels: group.dataLabels as false | ScatterDataLabels }),
  };
}
