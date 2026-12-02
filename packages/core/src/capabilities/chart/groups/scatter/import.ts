import { z } from "zod";

import { A_NS, C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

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
} from "../../chart-schema-fields.ts";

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

/** The native scatter style controls which series and point channels can be edited. */
function readScatterStyle(
  host: XmlElementCursor,
  showLine: boolean,
  showMarkers: boolean,
  ctx: ChartImportContext,
) {
  const spPr = readChartSpPr(host, ctx);
  const { color, line } = spPr === undefined ? {} : readSeriesSpPr(spPr);
  const markerCursor = host.child(C_NS, "marker");
  const marker =
    markerCursor === undefined
      ? undefined
      : readMarkerElement(markerCursor, ctx);
  const inactive =
    !showLine && line !== undefined
      ? spPr?.child(A_NS, "ln")
      : !showMarkers && marker !== undefined && marker !== false
        ? markerCursor
        : undefined;
  if (inactive !== undefined) {
    ctx.diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: { ...ctx.location, xpath: inactive.xpath },
      namespaceUri: inactive.namespaceUri,
      localName: inactive.localName,
      mechanismHint: "inactive-scatter-channel",
    });
  }
  return {
    ...(color === undefined ? {} : { color }),
    ...(!showLine || line === undefined ? {} : { line }),
    ...(!showMarkers || marker === undefined ? {} : { marker }),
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

  const showLine = groupLine !== undefined && groupLine !== false;
  const style = readScatterStyle(serCursor, showLine, groupMarkers, ctx);
  const pointsRecord: Record<number, ScatterChartPoint> = {};
  for (const dPt of serCursor.children(C_NS, "dPt")) {
    const pointIdx = readIntVal(dPt.child(C_NS, "idx"));
    const pointStyle = readScatterStyle(dPt, showLine, groupMarkers, ctx);
    consumeSubtree(dPt);
    if (
      pointIdx !== undefined &&
      pointIdx >= 0 &&
      Object.keys(pointStyle).length > 0
    ) {
      pointsRecord[pointIdx] = pointStyle;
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
      ...style,
      ...(seriesDataLabels === undefined
        ? {}
        : { dataLabels: seriesDataLabels as false | ScatterDataLabels }),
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
  const sanitizedScatterSeries = group.series.map((item) => {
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
