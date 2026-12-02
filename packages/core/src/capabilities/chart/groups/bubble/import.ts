import {
  A_NS,
  C_NS,
  XmlElementCursor,
  type ImportDiagnostic,
} from "#/kernel/pptx-read/index.ts";

import { readChartFill } from "../../chart-fill.ts";
import {
  consumeSubtree,
  directElementChild,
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

/** Recognize only a standalone screen overlay. Trying the shared fill reader on
 * a separate cursor keeps a partially supported external effect in the import report. */
function readBubbleFill(shape: XmlElementCursor, ctx: ChartImportContext) {
  const base = readChartFill(shape, ctx);
  if (base !== "#000000") return base;
  const effects = directElementChild(shape.element, A_NS, "effectLst");
  const solid = directElementChild(shape.element, A_NS, "solidFill");
  const black =
    solid === undefined
      ? undefined
      : directElementChild(solid, A_NS, "srgbClr");
  if (
    effects === undefined ||
    black?.getAttribute("val") !== "000000" ||
    black.children.length !== 0
  )
    return base;
  const probe = XmlElementCursor.createRoot(effects, shape.part);
  const overlay = probe.child(A_NS, "fillOverlay");
  if (overlay?.attr("blend") !== "screen") return base;
  const diagnostics: ImportDiagnostic[] = [];
  const gradient = readChartFill(overlay, { ...ctx, diagnostics });
  if (
    gradient === undefined ||
    typeof gradient !== "object" ||
    !("stops" in gradient) ||
    !gradient.stops.every(
      ({ color }) =>
        typeof color !== "object" ||
        !("alpha" in color) ||
        (color.alpha ?? 1) === 1,
    ) ||
    diagnostics.length > 0 ||
    probe.collectUnconsumed().length > 0
  )
    return base;
  consumeSubtree(shape.child(A_NS, "effectLst")!);
  return gradient;
}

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
      const color =
        shape === undefined ? undefined : readBubbleFill(shape, ctx);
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
