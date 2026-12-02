import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import { readChartFill } from "../../chart-fill.ts";
import {
  readBoolVal,
  readIntVal,
  readValAttr,
  readChartSpPr,
  consumeBenignChartSpPr,
  readLineFromSpPr,
  type GroupImportAxes,
  type ChartImportContext,
  type NativeChartTextStyle,
} from "../../chart-import-fields.ts";
import {
  readXYGroup,
  readNumericVector,
  alignNumericVector,
  normalizeXYSeries,
  xyAxes,
} from "../../chart-import-xy.ts";

function readHighlight(host: XmlElementCursor, ctx: ChartImportContext) {
  const node = host.child(C_NS, "bubble3D");
  if (node !== undefined && readBoolVal(node, true))
    ctx.diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      namespaceUri: node.namespaceUri,
      localName: node.localName,
      location: { ...ctx.location, xpath: node.xpath },
    });
}
export function readBubbleGroup(
  host: XmlElementCursor,
  style: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  readHighlight(host, ctx);
  const data = readXYGroup(
    host,
    "bubble",
    style,
    ctx,
    (cursor) => {
      readHighlight(cursor, ctx);
      const shape = readChartSpPr(cursor, ctx, true);
      const color = shape === undefined ? undefined : readChartFill(shape, ctx);
      const line =
        shape === undefined ? undefined : readLineFromSpPr(shape).line;
      if (shape !== undefined) consumeBenignChartSpPr(shape);
      const invertIfNegative = readBoolVal(
        cursor.child(C_NS, "invertIfNegative"),
        true,
      );
      return {
        ...(color === undefined ? {} : { color }),
        ...(line === undefined ? {} : { line }),
        ...(invertIfNegative === undefined ? {} : { invertIfNegative }),
      };
    },
    (ser) => {
      const x = readNumericVector(ser, "xVal");
      const y = readNumericVector(ser, "yVal");
      const size = readNumericVector(ser, "bubbleSize");
      const length = Math.max(x.length, y.length, size.length);
      return {
        x: alignNumericVector(x, length),
        y: alignNumericVector(y, length),
        size: alignNumericVector(size, length),
      };
    },
  );
  const scale = readIntVal(host.child(C_NS, "bubbleScale"));
  const sizeRepresents = readValAttr(host.child(C_NS, "sizeRepresents"));
  const showNegativeBubbles = readBoolVal(
    host.child(C_NS, "showNegBubbles"),
    true,
  );
  return {
    ...data,
    kind: "bubble" as const,
    ...(scale !== undefined && scale >= 0 && scale <= 300
      ? { bubbleScale: scale }
      : {}),
    ...(sizeRepresents === "area" || sizeRepresents === "w"
      ? { sizeRepresents: sizeRepresents === "w" ? "width" : "area" }
      : {}),
    ...(showNegativeBubbles === undefined ? {} : { showNegativeBubbles }),
  };
}
export function buildBubbleGroup(
  group: ReturnType<typeof readBubbleGroup>,
  context: GroupImportAxes,
) {
  const { xpath: _xpath, axisIds, series, ...props } = group;
  const axes = xyAxes(axisIds, context);
  return {
    ...props,
    data: { kind: "xy" },
    series: series.map((item) => normalizeXYSeries(item, context)),
    ...(axes === undefined ? {} : { axes }),
  };
}
