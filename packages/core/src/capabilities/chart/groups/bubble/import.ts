import {
  A_NS,
  C_NS,
  XmlElementCursor,
  type ImportDiagnostic,
} from "#/kernel/pptx-read/index.ts";

import {
  chartAccentSlot,
  type ChartFill,
  readChartFill,
} from "../../chart-fill.ts";
import {
  consumeSubtree,
  directElementChild,
  stableJsonEqual,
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
import { bubbleFillMode } from "./fill.ts";
import type { BubbleChartPoint, BubbleChartSeries } from "./types.ts";

/** Inspect the effect on its own cursor so a partial match leaves the original
 * effect available to the import report, including any unknown sibling effects. */
function screenOverlay(shape: XmlElementCursor, ctx: ChartImportContext) {
  const element = directElementChild(shape.element, A_NS, "effectLst");
  if (
    element === undefined ||
    Array.from(shape.element.children).some(
      (child) =>
        child.namespaceURI === A_NS &&
        (child.localName === "effectDag" ||
          child.localName === "pattFill" ||
          child.localName === "blipFill"),
    )
  )
    return undefined;
  const probe = XmlElementCursor.createRoot(element, shape.part);
  const overlay = probe.child(A_NS, "fillOverlay");
  if (overlay?.attr("blend") !== "screen") return undefined;
  const gradient = directElementChild(overlay.element, A_NS, "gradFill");
  if (gradient !== undefined) {
    const path = directElementChild(gradient, A_NS, "path");
    const tile = directElementChild(gradient, A_NS, "tileRect");
    const edges = ["l", "t", "r", "b"];
    if (path !== undefined) {
      const center = directElementChild(path, A_NS, "fillToRect");
      if (
        path.getAttribute("path") !== "circle" ||
        edges.some((edge) => center?.getAttribute(edge) !== "50000")
      )
        return undefined;
    }
    if (
      tile !== undefined &&
      edges.some((edge) => Number(tile.getAttribute(edge) ?? "0") !== 0)
    )
      return undefined;
  }
  const solid = directElementChild(overlay.element, A_NS, "solidFill");
  if (solid !== undefined) {
    const white = directElementChild(solid, A_NS, "srgbClr");
    if (
      white?.getAttribute("val")?.toUpperCase() !== "FFFFFF" ||
      white.children.length !== 0
    )
      return undefined;
  }
  const diagnostics: ImportDiagnostic[] = [];
  const fill = readChartFill(overlay, { ...ctx, diagnostics });
  return !diagnostics.length && !probe.collectUnconsumed().length
    ? fill
    : undefined;
}

function readBubbleStyle(
  shape: XmlElementCursor,
  ctx: ChartImportContext,
  showNegatives: boolean,
  parent?: BubbleChartPoint,
  defaultFill?: ChartFill,
): BubbleChartPoint {
  const overlay = screenOverlay(shape, ctx);
  const solid = directElementChild(shape.element, A_NS, "solidFill");
  const probe =
    solid === undefined || overlay !== "#FFFFFF"
      ? undefined
      : XmlElementCursor.createRoot(solid, shape.part);
  const slot = probe?.child(A_NS, "schemeClr");
  const emptyBase =
    showNegatives &&
    parent !== undefined &&
    overlay === "#FFFFFF" &&
    slot?.attr("val") === "phClr" &&
    slot.child(A_NS, "alpha")?.attr("val") === "0" &&
    probe?.collectUnconsumed().length === 0;
  if (emptyBase) consumeSubtree(shape.child(A_NS, "solidFill")!);
  const base = emptyBase ? "none" : readChartFill(shape, ctx);
  const black =
    solid === undefined
      ? undefined
      : directElementChild(solid, A_NS, "srgbClr");
  const gradient =
    base === "#000000" &&
    black?.getAttribute("val") === "000000" &&
    black.children.length === 0 &&
    bubbleFillMode(overlay) === "opaque-gradient";
  const mask =
    showNegatives &&
    parent !== undefined &&
    overlay === "#FFFFFF" &&
    (base !== "none" || emptyBase) &&
    bubbleFillMode(base ?? parent.color) === "transparent";
  const effects = directElementChild(shape.element, A_NS, "effectLst");
  const reset =
    effects !== undefined &&
    effects.children.length === 0 &&
    effects.attributes.length === 0;
  if (gradient || mask) consumeSubtree(shape.child(A_NS, "effectLst")!);
  const fill = gradient ? overlay : base;
  const stroke = readLineFromSpPr(shape).line;
  consumeBenignChartSpPr(shape);
  // Desktop point shapes replace the whole series shape. Restore inheritance for
  // duplicated fields only when the recognized native composition required them.
  const composed =
    showNegatives && parent !== undefined && (gradient || mask || reset);
  const inheritColor =
    composed &&
    !mask &&
    stroke !== undefined &&
    fill !== "#FFFFFF" &&
    stableJsonEqual(fill, parent.color ?? defaultFill);
  const inheritLine =
    composed &&
    (mask || fill !== undefined) &&
    stableJsonEqual(stroke, parent.line);
  return {
    ...(fill === undefined || inheritColor ? {} : { color: fill }),
    ...(stroke === undefined || inheritLine ? {} : { line: stroke }),
  };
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
  const showNegativeBubbles = readBoolVal(
    host.child(C_NS, "showNegBubbles"),
    true,
  );
  const varyColors = readBoolVal(host.child(C_NS, "varyColors"), true);
  const data = readXYGroup<
    BubbleChartPoint,
    Pick<BubbleChartSeries, "x" | "y" | "size">
  >(
    host,
    "bubble",
    style,
    ctx,
    (cursor, parent) => {
      readHighlight(cursor, ctx);
      const shape = readChartSpPr(cursor, ctx, true);
      const appearance =
        shape === undefined
          ? {}
          : readBubbleStyle(
              shape,
              ctx,
              showNegativeBubbles === true,
              parent?.style,
              parent === undefined
                ? undefined
                : chartAccentSlot(
                    varyColors ? parent.pointIndex : parent.seriesIndex,
                  ),
            );
      const invertIfNegative = readBoolVal(
        cursor.child(C_NS, "invertIfNegative"),
        true,
      );
      return {
        ...appearance,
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
