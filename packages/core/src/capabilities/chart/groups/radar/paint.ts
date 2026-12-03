import type { Rect } from "#/kernel/capability.ts";

import { solidChartColor } from "../../chart-fill.ts";
import type { ParsedRadarGroup } from "../../chart-model.ts";
import { formatAxisValue } from "../../chart-number-format.ts";
import {
  resolvePointSegmentStroke,
  strokesEqual,
} from "../../preview/line-path.ts";
import {
  renderMarkerSvg,
  resolveEffectiveMarker,
} from "../../preview/markers.ts";
import {
  chartAccentSlot,
  resolveChartLineStroke,
  strokeAttrs,
} from "../../preview/style.ts";
import {
  measureChartText,
  mergeChartTextStyle,
  renderChartTextSvg,
} from "../../preview/text-render.ts";
import type {
  PlottedPointAnchor,
  ValueAxisScale,
} from "../../preview/types.ts";
import type { GroupPaintContext, PaintedGroup } from "../paint-context.ts";

type PolarContext = Pick<
  GroupPaintContext,
  "plotRect" | "baseChartTextStyle" | "theme" | "slideNumber"
>;

function polarGeometry(
  group: ParsedRadarGroup,
  { plotRect, theme, slideNumber, baseChartTextStyle }: PolarContext,
) {
  const categories = group.data.categories;
  const category = group.axes.category;
  const labels = categories.map((text, index) => {
    const angle =
      ((category.spec.reversed === true ? -1 : 1) * 2 * Math.PI * index) /
        categories.length -
      Math.PI / 2;
    const style = mergeChartTextStyle(baseChartTextStyle, category.spec.style);
    const textOptions = {
      text,
      style,
      theme,
      slideNumber,
      labelPath: `Chart.axes.${category.name}.style`,
    };
    const measured = measureChartText(textOptions);
    return { dx: Math.cos(angle), dy: Math.sin(angle), textOptions, measured };
  });
  const visibleLabels =
    category.spec.visible !== false &&
    category.spec.tickLabelPosition !== "none";
  const cx = plotRect.x + plotRect.width / 2,
    cy = plotRect.y + plotRect.height / 2;
  let radius = Math.min(plotRect.width, plotRect.height) / 2;
  if (visibleLabels) {
    for (const { dx, dy, measured } of labels) {
      if (Math.abs(dx) > 1e-6)
        radius = Math.min(
          radius,
          (plotRect.width / 2 - measured.width / 2) / Math.abs(dx) -
            measured.width / 2 -
            4,
        );
      if (Math.abs(dy) > 1e-6)
        radius = Math.min(
          radius,
          (plotRect.height / 2 - measured.height / 2) / Math.abs(dy) -
            measured.height / 2 -
            4,
        );
    }
  }
  return { cx, cy, radius: Math.max(1, radius), labels, visibleLabels };
}

export function renderRadarAxes(
  group: ParsedRadarGroup,
  scale: ValueAxisScale,
  ctx: PolarContext,
) {
  const { cx, cy, radius, labels, visibleLabels } = polarGeometry(group, ctx);
  const { category, value } = group.axes;
  const grid: string[] = [],
    text: string[] = [];
  const axisStroke = resolveChartLineStroke(
    category.spec.gridlines,
    ctx.theme,
    { color: "dk1", alpha: 0.25 },
  );
  const categorySpec =
    category.spec.kind === "category" ? category.spec : undefined;
  const labelGap = (3 * (categorySpec?.labelOffset ?? 100)) / 100;
  for (const [index, { dx, dy, measured, textOptions }] of labels.entries()) {
    const x = cx + radius * dx,
      y = cy + radius * dy;
    if (category.spec.visible !== false && axisStroke)
      grid.push(
        `<line x1="${cx}" y1="${cy}" x2="${x}" y2="${y}" ${strokeAttrs(axisStroke)}/>`,
      );
    if (visibleLabels && index % (categorySpec?.tickLabelSkip ?? 1) === 0) {
      const width = measured.width + 2,
        height = measured.height + 2;
      const box = {
        x: x + dx * (width / 2 + labelGap) - width / 2,
        y: y + dy * (height / 2 + labelGap) - height / 2,
        width,
        height,
      };
      text.push(renderChartTextSvg({ ...textOptions, box, measured }));
    }
  }
  if (value.spec.visible !== false) {
    for (const [ticks, setting, major] of [
      [scale.minorTicks, value.spec.minorGridlines ?? false, false],
      [scale.majorTicks, value.spec.gridlines, true],
    ] as const) {
      const stroke = resolveChartLineStroke(setting, ctx.theme, {
        color: "dk1",
        alpha: major ? 0.25 : 0.12,
      });
      for (const tick of ticks) {
        const r = radius * scale.mapValue(tick);
        if (stroke && r > 0 && labels.length >= 3) {
          const points = labels
            .map(({ dx, dy }) => `${cx + dx * r},${cy + dy * r}`)
            .join(" ");
          grid.push(
            `<polygon points="${points}" fill="none" ${strokeAttrs(stroke)}/>`,
          );
        }
        if (major && value.spec.tickLabelPosition !== "none") {
          const options = {
            text: formatAxisValue(
              tick,
              scale.numberFormat,
              value.spec.displayUnits,
            ),
            style: mergeChartTextStyle(
              ctx.baseChartTextStyle,
              value.spec.style,
            ),
            theme: ctx.theme,
            slideNumber: ctx.slideNumber,
            labelPath: `Chart.axes.${value.name}.style`,
          };
          const measured = measureChartText(options);
          const box: Rect = {
            x: cx + 3,
            y: cy - r - measured.height / 2,
            width: measured.width + 2,
            height: measured.height + 2,
          };
          text.push(renderChartTextSvg({ ...options, measured, box }));
        }
      }
    }
  }
  return { grid: grid.join(""), labels: text.join("") };
}

export function paintRadar(
  group: ParsedRadarGroup,
  ctx: GroupPaintContext,
): PaintedGroup {
  const scale = ctx.scales.get(group.axes.value.name);
  if (scale?.kind !== "value") throw new Error("Missing radar radius scale");
  const { cx, cy, radius, labels } = polarGeometry(group, ctx);
  const paths: string[] = [],
    markers: string[] = [],
    anchors: PlottedPointAnchor[] = [];
  for (const series of group.series) {
    const color =
      solidChartColor(series.color) ?? chartAccentSlot(series.seriesIndex);
    const stroke = resolveChartLineStroke(series.line, ctx.theme, {
      color,
      width: 2,
    })!;
    const coords = labels.map(({ dx, dy }, index) => {
      const value =
        series.values[index] ?? (ctx.displayBlanksAs === "zero" ? 0 : null);
      if (value === null || (scale.logBase !== undefined && value <= 0))
        return undefined;
      const r = radius * Math.max(0, Math.min(1, scale.mapValue(value)));
      const x = cx + r * dx,
        y = cy + r * dy;
      const override = series.points?.[index];
      const marker = group.filled
        ? undefined
        : resolveEffectiveMarker({
            groupDefaultEnabled: group.markers,
            seriesMarker:
              series.marker ??
              (group.varyColors && group.markers
                ? { symbol: "auto" }
                : undefined),
            pointMarker: override?.marker,
            seriesColor: solidChartColor(series.color),
            pointColor: solidChartColor(override?.color),
            seriesIndex: group.varyColors ? index : series.seriesIndex,
            theme: ctx.theme,
          });
      if (marker) markers.push(renderMarkerSvg(x, y, marker, ctx.paintFill));
      anchors.push({
        kind: "point",
        radialLabelSide:
          Math.abs(dx) > Math.abs(dy)
            ? dx > 0
              ? "right"
              : "left"
            : dy > 0
              ? "bottom"
              : "top",
        x,
        y,
        groupIndex: ctx.groupIndex,
        groupSeriesIndex: series.groupSeriesIndex,
        seriesIndex: series.seriesIndex,
        pointIndex: index,
        value,
        category: labels[index]!.textOptions.text,
        seriesName: series.name,
        ...(marker ? { markerRadius: marker.radius } : {}),
      });
      return `${x},${y}`;
    });
    if (!group.filled && coords.length >= 2) {
      // Each incoming edge, including the closing edge, takes the endpoint's point style
      // even when varyColors is false so explicit point overrides style their incoming edge.
      const edges: {
        readonly start: string;
        readonly end: string;
        readonly edge: ReturnType<typeof resolvePointSegmentStroke>;
      }[] = [];
      let needsPerEdge = group.varyColors === true;
      for (const [index, end] of coords.entries()) {
        const start = coords[(index + coords.length - 1) % coords.length];
        if (start === undefined || end === undefined) continue;
        const point = series.points?.[index];
        const edge = resolvePointSegmentStroke({
          pointLine: point?.line,
          pointColor: solidChartColor(point?.color),
          varyingPointIndex: group.varyColors ? index : undefined,
          seriesLine: series.line,
          seriesColor: solidChartColor(series.color),
          seriesIndex: series.seriesIndex,
          baseStroke: stroke,
          theme: ctx.theme,
        });
        if (!strokesEqual(edge, stroke)) {
          needsPerEdge = true;
        }
        edges.push({ start, end, edge });
      }
      if (needsPerEdge) {
        for (const { start, end, edge } of edges) {
          paths.push(
            `<path d="M${start}L${end}" fill="none" ${strokeAttrs(edge)}/>`,
          );
        }
        continue;
      }
    }
    // Start after a gap so the last-to-first edge survives when both endpoints exist.
    const gap = coords.indexOf(undefined);
    const ordered =
      gap < 0
        ? coords
        : [...coords.slice(gap + 1), ...coords.slice(0, gap + 1)];
    let d = "",
      move = true;
    for (const point of ordered) {
      if (point === undefined) {
        move = true;
        continue;
      }
      d += (move ? "M" : "L") + point;
      move = false;
    }
    if (!d) continue;
    if (gap < 0) d += "Z";
    const fill = ctx.paintFill(group.filled ? (series.color ?? color) : "none");
    paths.push(
      `<path d="${d}" fill="${fill.paint}" fill-opacity="${fill.opacity}" ${strokeAttrs(stroke)}/>`,
    );
  }
  return { svg: [...paths, ...markers].join(""), anchors };
}
