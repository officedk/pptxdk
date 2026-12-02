import type { ThemeContext } from "#/kernel/capability.ts";

import type {
  ParsedPieGroup,
  ParsedDoughnutGroup,
  ParsedOfPieGroup,
  ParsedChartSeries,
} from "../chart-model.ts";
import {
  resolveChartLineStroke,
  chartAccentSlot,
  type ChartFillPainter,
  strokeAttrs,
} from "./style.ts";
import type { PlottedSliceAnchor } from "./types.ts";
function buildSlicePath(options: {
  readonly ox: number;
  readonly oy: number;
  readonly innerR: number;
  readonly outerR: number;
  readonly startRad: number;
  readonly endRad: number;
  readonly spanDeg: number;
}): { readonly d: string; readonly fullCircle: boolean } {
  const { ox, oy, innerR, outerR, startRad, endRad, spanDeg } = options;

  // Split 360-degree slices into two 180-degree arcs so SVG A does not collapse coincident endpoints.
  if (spanDeg >= 359.999) {
    const oppRad = startRad + Math.PI;
    const ox1 = ox + outerR * Math.cos(startRad);
    const oy1 = oy + outerR * Math.sin(startRad);
    const ox2 = ox + outerR * Math.cos(oppRad);
    const oy2 = oy + outerR * Math.sin(oppRad);
    if (innerR <= 0.001) {
      return {
        d: `M${ox1} ${oy1}A${outerR} ${outerR} 0 1 1 ${ox2} ${oy2}A${outerR} ${outerR} 0 1 1 ${ox1} ${oy1}Z`,
        fullCircle: true,
      };
    }
    const ix1 = ox + innerR * Math.cos(startRad);
    const iy1 = oy + innerR * Math.sin(startRad);
    const ix2 = ox + innerR * Math.cos(oppRad);
    const iy2 = oy + innerR * Math.sin(oppRad);
    return {
      d: `M${ox1} ${oy1}A${outerR} ${outerR} 0 1 1 ${ox2} ${oy2}A${outerR} ${outerR} 0 1 1 ${ox1} ${oy1}M${ix1} ${iy1}A${innerR} ${innerR} 0 1 0 ${ix2} ${iy2}A${innerR} ${innerR} 0 1 0 ${ix1} ${iy1}Z`,
      fullCircle: true,
    };
  }

  const largeArc = spanDeg > 180 ? 1 : 0;
  const x1 = ox + outerR * Math.cos(startRad);
  const y1 = oy + outerR * Math.sin(startRad);
  const x2 = ox + outerR * Math.cos(endRad);
  const y2 = oy + outerR * Math.sin(endRad);

  if (innerR <= 0.001) {
    return {
      d: `M${ox} ${oy}L${x1} ${y1}A${outerR} ${outerR} 0 ${largeArc} 1 ${x2} ${y2}Z`,
      fullCircle: false,
    };
  }

  const x3 = ox + innerR * Math.cos(endRad);
  const y3 = oy + innerR * Math.sin(endRad);
  const x4 = ox + innerR * Math.cos(startRad);
  const y4 = oy + innerR * Math.sin(startRad);
  return {
    d: `M${x1} ${y1}A${outerR} ${outerR} 0 ${largeArc} 1 ${x2} ${y2}L${x3} ${y3}A${innerR} ${innerR} 0 ${largeArc} 0 ${x4} ${y4}Z`,
    fullCircle: false,
  };
}

export type SliceGeometry = PlottedSliceAnchor & {
  readonly needsSeparator: boolean;
};

export function sliceShapeAttributes(
  series: ParsedChartSeries,
  pointIndex: number,
  varyColors: boolean | undefined,
  needsSeparator: boolean,
  theme: ThemeContext,
  paintFill: ChartFillPainter,
  clearOutline = false,
) {
  const point = series.points?.[pointIndex];
  const fill = paintFill(
    point?.color ??
      series.color ??
      chartAccentSlot(varyColors === false ? series.seriesIndex : pointIndex),
  );
  const lineSpec = point?.line ?? series.line;
  const stroke = clearOutline
    ? undefined
    : lineSpec !== undefined
      ? resolveChartLineStroke(lineSpec, theme, { color: "dk1", width: 1 })
      : needsSeparator
        ? { hex: "FFFFFF", alpha: 0.9, width: 1 }
        : undefined;
  const strokeAttr = stroke === undefined ? "" : ` ${strokeAttrs(stroke)}`;
  return `fill="${fill.paint}" fill-opacity="${fill.opacity}"${strokeAttr}`;
}
export function renderCircularSlices(
  group: ParsedPieGroup | ParsedDoughnutGroup | ParsedOfPieGroup,
  anchors: readonly SliceGeometry[],
  theme: ThemeContext,
  paintFill: ChartFillPainter,
): string {
  return anchors
    .map((anchor) => {
      const series = group.series[anchor.groupSeriesIndex]!;
      const { d, fullCircle } = buildSlicePath({
        ox: anchor.cx,
        oy: anchor.cy,
        innerR: anchor.innerR,
        outerR: anchor.outerR,
        startRad: anchor.startAngleRad,
        endRad: anchor.endAngleRad,
        spanDeg: anchor.spanDeg,
      });
      const attributes = sliceShapeAttributes(
        series,
        anchor.pointIndex,
        group.varyColors,
        anchor.needsSeparator,
        theme,
        paintFill,
        (group.kind === "pieOfPie" || group.kind === "barOfPie") &&
          anchor.pointIndex === series.values.length &&
          group.summarySlice?.border === "none",
      );
      const fillRuleAttr =
        fullCircle && anchor.innerR > 0.001 ? ' fill-rule="evenodd"' : "";
      return `<path d="${d}" ${attributes}${fillRuleAttr}/>`;
    })
    .join("");
}
