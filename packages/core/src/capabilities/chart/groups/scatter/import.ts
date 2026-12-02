import { z } from "zod";

import { A_NS, C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  readChartSpPr,
  readSeriesSpPr,
  readMarkerElement,
  consumeSubtree,
  type ChartImportContext,
  type NativeChartTextStyle,
  type GroupImportAxes,
} from "../../chart-import-fields.ts";
import {
  readXYGroup,
  readNumericVector,
  alignNumericVector,
  normalizeXYSeries,
  xyAxes,
} from "../../chart-import-xy.ts";
import type { ScatterLine } from "../../chart-schema-fields.ts";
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

  const data = readXYGroup(
    groupCursor,
    "scatter",
    inheritedChartStyle,
    ctx,
    (host) =>
      readScatterStyle(
        host,
        line !== undefined && line !== false,
        markers,
        ctx,
      ),
    (ser) => {
      const x = readNumericVector(ser, "xVal");
      const y = readNumericVector(ser, "yVal");
      const length = Math.max(x.length, y.length);
      const smooth = ser.child(C_NS, "smooth");
      if (smooth !== undefined) consumeSubtree(smooth);
      return {
        x: alignNumericVector(x, length),
        y: alignNumericVector(y, length),
      };
    },
  );
  return { ...data, kind: "scatter" as const, line, markers };
}
export function buildScatterGroup(
  group: ReturnType<typeof readScatterGroup>,
  context: GroupImportAxes,
) {
  const axes = xyAxes(group.axisIds, context);
  return {
    kind: group.kind,
    data: { kind: "xy" },
    series: group.series.map((series) => normalizeXYSeries(series, context)),
    ...(axes === undefined ? {} : { axes }),
    ...(group.line === undefined ? {} : { line: group.line }),
    markers:
      group.line === undefined || group.line === false ? true : group.markers,
    ...(group.varyColors === undefined ? {} : { varyColors: group.varyColors }),
    ...(group.dataLabels === undefined ? {} : { dataLabels: group.dataLabels }),
  };
}
