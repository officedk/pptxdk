import type { ParsedOfPieGroup } from "../../chart-model.ts";
import {
  renderCircularSlices,
  sliceShapeAttributes,
  type SliceGeometry,
} from "../../preview/circular-slices.ts";
import { layoutSliceDataLabels } from "../../preview/data-labels.ts";
import { resolveChartLineStroke, strokeAttrs } from "../../preview/style.ts";
import type { PlottedBarAnchor } from "../../preview/types.ts";
import { assertNever } from "../emit-context.ts";
import type { GroupPaintContext, PaintedGroup } from "../paint-context.ts";
import type { OfPieSplit } from "./types.ts";

type Slice = { index: number; value: number };
const turn = 2 * Math.PI;

function secondaryPoints(
  split: OfPieSplit,
  values: readonly (number | null)[],
  total: number,
) {
  switch (split.kind) {
    case "auto":
    case "position": {
      const count =
        split.kind === "position" ? split.count : Math.ceil(values.length / 3);
      return values.map((_, i) => i >= values.length - count);
    }
    case "value":
    case "percent": {
      const threshold =
        split.kind === "value"
          ? split.threshold
          : (split.threshold / 100) * total;
      return values.map((value) => (value ?? 0) < threshold);
    }
    case "custom": {
      const indices = new Set(split.indices);
      return values.map((_, i) => indices.has(i));
    }
  }
  return assertNever(split);
}

/** Touch the outside edge of the secondary pie even when its wedges are individually exploded. */
function secondaryTangent(
  wedges: readonly SliceGeometry[],
  x1: number,
  y1: number,
  sign: number,
) {
  let extreme = -Infinity;
  let x2 = 0,
    y2 = 0;
  for (const wedge of wedges) {
    const r = wedge.outerR;
    const vx = x1 - wedge.cx,
      vy = y1 - wedge.cy;
    const tangent =
      Math.atan2(vy, vx) -
      sign * Math.acos(Math.min(1, r / Math.hypot(vx, vy)));
    const offset = (((tangent - wedge.startAngleRad) % turn) + turn) % turn;
    const candidates = [wedge.startAngleRad, wedge.endAngleRad];
    if (offset <= wedge.endAngleRad - wedge.startAngleRad)
      candidates.push(tangent);
    for (const a of candidates) {
      const x = wedge.cx + r * Math.cos(a),
        y = wedge.cy + r * Math.sin(a);
      const slope = sign * Math.atan2(y - y1, x - x1);
      if (slope > extreme) {
        extreme = slope;
        x2 = x;
        y2 = y;
      }
    }
  }
  return { x: x2, y: y2 };
}

function layout(
  group: ParsedOfPieGroup,
  ctx: GroupPaintContext,
  scale: number,
) {
  const series = group.series[0];
  const { values, categories } = series;
  const total = values.reduce<number>((sum, value) => sum + (value ?? 0), 0);
  const primary: Slice[] = [],
    secondary: Slice[] = [];
  const membership = secondaryPoints(group.split, values, total);
  for (const [index, value] of values.entries()) {
    if (value !== null && value > 0)
      (membership[index] ? secondary : primary).push({ index, value });
  }
  const subtotal = secondary.reduce((sum, item) => sum + item.value, 0);
  if (subtotal > 0) primary.push({ index: values.length, value: subtotal });

  const { plotRect: box } = ctx;
  const ratio = group.secondPlotSize / 100;
  // Measure both plots in primary radii. The secondary column is half as wide as it is tall.
  const bar = group.kind === "barOfPie";
  const secondaryHalfWidth = ratio * (bar ? 0.5 : 1);
  const explosion = (i: number) =>
    Math.min(
      100,
      series.points?.[i]?.explosion ?? series.explosion ?? group.explosion ?? 0,
    ) / 100;
  const primaryExtent = primary.reduce(
    (max, p) => Math.max(max, 1 + explosion(p.index)),
    1,
  );
  const secondaryExtent = bar
    ? 1
    : secondary.reduce((max, p) => Math.max(max, 1 + explosion(p.index)), 1);
  // Native pies measure the gap in primary radii; a secondary column uses half that width.
  const gap = ((bar ? 0.5 : 1) * group.gapWidth) / 100;
  const width =
    2 * primaryExtent + gap + 2 * secondaryHalfWidth * secondaryExtent;
  const radius =
    Math.min(
      box.width / width,
      box.height / (2 * Math.max(primaryExtent, ratio * secondaryExtent)),
    ) * scale;
  const r = ratio * radius;
  const left = box.x + (box.width - width * radius) / 2;
  const cx = left + primaryExtent * radius,
    cy = box.y + box.height / 2;
  const sx = left + (width - secondaryHalfWidth * secondaryExtent) * radius;
  const stacks: PlottedBarAnchor[] = [];
  const wedges: SliceGeometry[] = [];
  const halfAngle = total > 0 ? (Math.PI * subtotal) / total : 0;
  function ring(
    items: Slice[],
    sum: number,
    x: number,
    size: number,
    start: number,
  ) {
    let angle = start;
    for (const { index, value } of items) {
      const span = (turn * value) / sum,
        mid = angle + span / 2;
      const offset = size * explosion(index);
      wedges.push({
        kind: "slice",
        groupIndex: ctx.groupIndex,
        groupSeriesIndex: 0,
        seriesIndex: series.seriesIndex,
        pointIndex: index,
        category: categories[index] ?? "Other",
        seriesName: series.name,
        value,
        percent: value / total,
        sliceSum: sum,
        cx: x + offset * Math.cos(mid),
        cy: cy + offset * Math.sin(mid),
        innerR: 0,
        outerR: size,
        startAngleRad: angle,
        endAngleRad: angle + span,
        midAngleRad: mid,
        spanDeg: (span * 180) / Math.PI,
        needsSeparator: false,
      });
      angle += span;
    }
  }
  ring(primary, total, cx, radius, halfAngle);
  const aggregate = subtotal > 0 ? wedges.at(-1) : undefined;
  const primaryCount = wedges.length;
  if (bar) {
    let top = cy - r;
    for (const { index, value } of secondary) {
      const height = (2 * r * value) / subtotal;
      stacks.push({
        kind: "bar",
        groupIndex: ctx.groupIndex,
        groupSeriesIndex: 0,
        seriesIndex: series.seriesIndex,
        pointIndex: index,
        value,
        category: categories[index]!,
        seriesName: series.name,
        x: sx - secondaryHalfWidth * radius,
        y: top,
        width: 2 * secondaryHalfWidth * radius,
        height,
        horizontal: true,
        isNegative: false,
        valueEndSide: "right",
        percent: value / total,
      });
      top += height;
    }
  } else ring(secondary, subtotal, sx, r, halfAngle);
  const stroke = resolveChartLineStroke(group.seriesLines, ctx.theme);
  const connections: string[] = [];
  if (aggregate && stroke && radius > 0) {
    const dx = (bar ? sx - secondaryHalfWidth * radius : sx) - aggregate.cx;
    const tangentAngle = bar
      ? Math.atan2(r, dx) + Math.acos(Math.min(1, radius / Math.hypot(dx, r)))
      : Math.acos(Math.max(-1, Math.min(1, (radius - r) / dx)));
    for (const sign of [-1, 1]) {
      const angle = sign * Math.min(halfAngle, tangentAngle);
      const x1 = aggregate.cx + radius * Math.cos(angle),
        y1 = aggregate.cy + radius * Math.sin(angle);
      let x2 = sx - secondaryHalfWidth * radius,
        y2 = cy + sign * r;
      if (!bar) {
        ({ x: x2, y: y2 } = secondaryTangent(
          wedges.slice(primaryCount),
          x1,
          y1,
          sign,
        ));
      }
      connections.push(
        `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" ${strokeAttrs(stroke)}/>`,
      );
    }
  }
  return { wedges, stacks, connections };
}

export function paintOfPie(
  group: ParsedOfPieGroup,
  ctx: GroupPaintContext,
): PaintedGroup {
  let geometry = layout(group, ctx, ctx.manualPlot ? 1 : 0.88);
  let labels = layoutSliceDataLabels(group, geometry.wedges, ctx);
  if (!ctx.manualPlot && labels.some((label) => label.outside)) {
    geometry = layout(group, ctx, 0.68);
    labels = layoutSliceDataLabels(group, geometry.wedges, ctx);
  }
  const { wedges, stacks, connections } = geometry;
  const bars = stacks.map((b) => {
    const attrs = sliceShapeAttributes(
      group.series[0],
      b.pointIndex,
      group.varyColors,
      false,
      ctx.theme,
      ctx.paintFill,
    );
    return `<rect x="${b.x}" y="${b.y}" width="${b.width}" height="${b.height}" ${attrs}/>`;
  });
  return {
    svg:
      connections.join("") +
      renderCircularSlices(group, wedges, ctx.theme, ctx.paintFill) +
      bars.join(""),
    anchors: [...wedges, ...stacks],
    sliceLabels: labels,
  };
}
