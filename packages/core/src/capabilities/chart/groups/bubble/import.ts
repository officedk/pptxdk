import {
  A_NS,
  C_NS,
  XmlElementCursor,
  type ImportDiagnostic,
} from "#/kernel/pptx-read/index.ts";

import {
  chartAccentSlot,
  readChartFill,
  solidChartColor,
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
import { needsWhiteBubbleBase } from "./fill.ts";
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
  accent?: ReturnType<typeof chartAccentSlot>,
): BubbleChartPoint {
  const base = readChartFill(shape, ctx);
  const point = showNegatives && parent !== undefined;
  const solid = directElementChild(shape.element, A_NS, "solidFill");
  const white = solid && directElementChild(solid, A_NS, "srgbClr");
  const overlay =
    point &&
    base === "#FFFFFF" &&
    white?.getAttribute("val")?.toUpperCase() === "FFFFFF" &&
    white.children.length === 0
      ? screenOverlay(shape, ctx)
      : undefined;
  const composed = overlay !== undefined && needsWhiteBubbleBase(overlay);
  if (composed) consumeSubtree(shape.child(A_NS, "effectLst")!);
  const fill = composed ? overlay : base;
  const stroke = readLineFromSpPr(shape).line;
  consumeBenignChartSpPr(shape);
  // Desktop point shapes must repeat inherited fields. Normalize those copies
  // so that editing the series later still updates its points.
  const defaultStroke = composed
    ? { color: solidChartColor(overlay) ?? accent, width: 1 }
    : undefined;
  const inheritColor =
    point &&
    (composed || stroke !== undefined) &&
    fill !== "#FFFFFF" &&
    stableJsonEqual(fill, parent.color ?? accent);
  const inheritLine =
    point &&
    fill !== undefined &&
    stableJsonEqual(stroke, parent.line ?? defaultStroke);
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
  const varyPointColors =
    varyColors === true &&
    host.element.ownerDocument?.getElementsByTagNameNS(C_NS, "ser").length ===
      1;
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
                    varyPointColors ? parent.pointIndex : parent.seriesIndex,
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
      const cached = readNumericVector(ser, "bubbleSize");
      const size = ctx.readBubbleSize?.(ser.element, cached) ?? cached;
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
