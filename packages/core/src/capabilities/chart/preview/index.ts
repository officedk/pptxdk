import { parseTextContent } from "#/capabilities/shared/text-service.ts";
import type { Rect, PaintContext, PaintOutput } from "#/kernel/capability.ts";
import { chartFillPaint } from "#chart/chart-fill.ts";
import { textOnlyChartStyle, type ParsedChart } from "#chart/chart-model.ts";
import type { ChartPlotArea } from "#chart/chart-types.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import type { ParsedChartGroup } from "../chart-model.ts";
import { renderColumnOrBarGroup } from "../groups/bar-column/paint.ts";
import { paintBubble } from "../groups/bubble/paint.ts";
import { visitChartGroup, type FamilyHandlers } from "../groups/families.ts";
import { renderLineOrAreaGroup } from "../groups/line-area/paint.ts";
import { paintOfPie } from "../groups/of-pie/paint.ts";
import type {
  GroupPaintContext,
  PaintedGroup,
} from "../groups/paint-context.ts";
import { paintCircular } from "../groups/pie-doughnut/paint.ts";
import { paintRadar, renderRadarAxes } from "../groups/radar/paint.ts";
import { renderScatterGroup } from "../groups/scatter/paint.ts";
import { paintStock } from "../groups/stock/paint.ts";
import { renderAxesSvg, renderGridlinesSvg } from "./axes-and-grid.ts";
import type { PlacedDataLabel } from "./data-labels.ts";
import { renderDataLabelsSvg } from "./data-labels.ts";
import { renderDataTable } from "./data-table.ts";
import { renderErrorBarsSvg } from "./error-bars.ts";
import { computeChartLayout } from "./layout.ts";
import { renderLegendSvg } from "./legend.ts";
import { buildAxisScales } from "./scales.ts";
import { createChartFillPainter } from "./style.ts";
import { resolveChartLineStroke, strokeAttrs } from "./style.ts";
import {
  createChartClipAllocator,
  mergeChartTextStyle,
  renderChartTextSvg,
  resolveChartFontSizePixels,
} from "./text-render.ts";
import { renderTrendlinesSvg } from "./trendlines.ts";
import type { PlottedPointAnchor } from "./types.ts";

/**
 * Renders a static SVG preview for a resolved chart without mutating or leaking into native emit.
 */
const groupPainters: FamilyHandlers<
  ParsedChartGroup,
  GroupPaintContext,
  PaintedGroup
> = {
  "bar-column": (group, context) =>
    renderColumnOrBarGroup({ group, ...context }),
  "line-area": (group, context) => renderLineOrAreaGroup({ group, ...context }),
  "of-pie": paintOfPie,
  "pie-doughnut": paintCircular,
  stock: paintStock,
  radar: paintRadar,
  bubble: paintBubble,
  scatter: (group, context) => renderScatterGroup({ group, ...context }),
};

export function drawChartPreview(
  parsed: ParsedChart,
  box: Rect,
  context: PaintContext,
): PaintOutput {
  if (
    !Number.isFinite(box.x) ||
    !Number.isFinite(box.y) ||
    !Number.isFinite(box.width) ||
    !Number.isFinite(box.height) ||
    box.width <= 1e-6 ||
    box.height <= 1e-6
  ) {
    return { svg: "" };
  }
  const baseChartTextStyle = textOnlyChartStyle(parsed.style);
  const { style: resolvedChartStyle } = parseTextContent(
    [],
    baseChartTextStyle,
    context.theme,
    { slideNumber: context.slideNumber },
    "Chart.style",
  );
  const baseFontSizePx = resolveChartFontSizePixels(
    resolvedChartStyle.fontSize,
  );

  const scales = buildAxisScales(parsed);
  const layout = computeChartLayout({
    parsed,
    box,
    scales,
    baseChartTextStyle,
    baseFontSizePx,
    theme: context.theme,
    slideNumber: context.slideNumber,
  });

  const clipAllocator = createChartClipAllocator(
    context.slideNumber,
    context.objectId,
  );
  const paintFill = createChartFillPainter(context.theme, clipAllocator);
  const outerClipId = clipAllocator.nextClipId();
  clipAllocator.defs.push(
    `<clipPath id="${outerClipId}" clipPathUnits="userSpaceOnUse"><rect x="${box.x}" y="${box.y}" width="${Math.max(0, box.width)}" height="${Math.max(0, box.height)}"/></clipPath>`,
  );
  const plotClipId = clipAllocator.nextClipId();
  clipAllocator.defs.push(
    `<clipPath id="${plotClipId}" clipPathUnits="userSpaceOnUse"><rect x="${layout.plotRect.x}" y="${layout.plotRect.y}" width="${Math.max(0, layout.plotRect.width)}" height="${Math.max(0, layout.plotRect.height)}"/></clipPath>`,
  );

  const bodyParts: string[] = [];

  function frameSvg(
    frame: Pick<ChartPlotArea, "fill" | "border"> | undefined,
    rect: Rect,
  ): string {
    if (frame?.fill === undefined && frame?.border === undefined) return "";
    const { paint, opacity } = chartFillPaint(
      frame.fill ?? "none",
      context.theme,
      clipAllocator.nextClipId(),
      clipAllocator.defs,
    );
    const stroke =
      frame.border === undefined || frame.border === "none"
        ? undefined
        : resolveChartLineStroke(frame.border, context.theme);
    return `<rect x="${rect.x}" y="${rect.y}" width="${rect.width}" height="${rect.height}" fill="${paint}" fill-opacity="${opacity}" ${stroke === undefined ? 'stroke="none"' : strokeAttrs(stroke)}/>`;
  }
  bodyParts.push(frameSvg(parsed.plotArea, layout.plotRect));
  const firstGroup = parsed.groups[0];
  const radialScale =
    firstGroup?.kind === "radar"
      ? scales.get(firstGroup.axes.value.name)
      : undefined;
  const polar =
    firstGroup?.kind === "radar" && radialScale?.kind === "value"
      ? renderRadarAxes(firstGroup, radialScale, {
          plotRect: layout.plotRect,
          baseChartTextStyle,
          theme: context.theme,
          slideNumber: context.slideNumber,
        })
      : undefined;
  // 1. Background gridlines
  bodyParts.push(
    polar?.grid ??
      renderGridlinesSvg({
        parsed,
        scales,
        plotRect: layout.plotRect,
        theme: context.theme,
      }),
  );

  // 2. Plotted series clipped to plotRect
  const anchors: PlottedPointAnchor[] = [];
  const plotParts: string[] = [];
  const sliceLabels: PlacedDataLabel[] = [];
  for (const [groupIndex, declared] of parsed.groups.entries()) {
    // Desktop renderers vary Cartesian points only when the whole chart has one series.
    const group =
      parsed.series.length > 1 &&
      declared.varyColors &&
      !isCircularGroup(declared)
        ? { ...declared, varyColors: false }
        : declared;
    const rendered = visitChartGroup(
      group,
      {
        groupIndex,
        scales,
        plotRect: layout.plotRect,
        displayBlanksAs: parsed.displayBlanksAs,
        baseChartTextStyle,
        theme: context.theme,
        slideNumber: context.slideNumber,
        manualPlot: parsed.plotArea?.layout !== undefined,
        paintFill,
      },
      groupPainters,
    );
    if (rendered.svg) plotParts.push(rendered.svg);
    anchors.push(...rendered.anchors);
    if (rendered.sliceLabels) sliceLabels.push(...rendered.sliceLabels);
  }
  const errorBarsSvg = renderErrorBarsSvg({
    parsed,
    anchors,
    scales,
    plotRect: layout.plotRect,
    theme: context.theme,
  });
  if (errorBarsSvg !== "") {
    plotParts.push(errorBarsSvg);
  }
  const trendlines = renderTrendlinesSvg({
    parsed,
    scales,
    plotRect: layout.plotRect,
    chartBox: box,
    baseChartTextStyle,
    theme: context.theme,
    slideNumber: context.slideNumber,
    clipAllocator,
  });
  if (trendlines.linesSvg !== "") {
    plotParts.push(trendlines.linesSvg);
  }
  if (plotParts.length > 0) {
    bodyParts.push(
      `<g clip-path="url(#${plotClipId})">${plotParts.join("")}</g>`,
    );
  }

  // Subtle zero baseline when a value axis spans negative and positive values without an axis line at zero.
  for (const axis of parsed.axes) {
    if (polar || axis.kind !== "value") continue;
    const valScale = scales.get(axis.name);
    if (valScale?.kind !== "value") continue;
    if (valScale.logBase !== undefined) continue;
    if (valScale.min < 0 && valScale.max > 0) {
      const zeroCoord = valScale.zeroScreen(layout.plotRect);
      const zeroStroke = resolveChartLineStroke(true, context.theme, {
        color: "dk1",
        width: 0.75,
        alpha: 0.35,
      })!;
      const path =
        axis.direction === "vertical"
          ? `M${layout.plotRect.x} ${zeroCoord}H${layout.plotRect.x + layout.plotRect.width}`
          : `M${zeroCoord} ${layout.plotRect.y}V${layout.plotRect.y + layout.plotRect.height}`;
      bodyParts.push(
        `<path d="${path}" ${strokeAttrs(zeroStroke)} fill="none"/>`,
      );
    }
  }

  // 3. Axes, tick marks, tick labels, and axis titles
  bodyParts.push(
    polar?.labels ?? "",
    renderAxesSvg({
      parsed,
      chartBox: box,
      layout,
      scales,
      baseChartTextStyle,
      baseFontSizePx,
      theme: context.theme,
      slideNumber: context.slideNumber,
      clipAllocator,
    }),
  );

  if (parsed.dataTable && layout.dataTableBox) {
    bodyParts.push(
      renderDataTable(
        parsed,
        parsed.dataTable,
        layout.dataTableBox,
        layout.plotRect,
        scales,
        context,
        paintFill,
        clipAllocator,
      ),
    );
  }

  // 4. Data labels & trendline annotations
  bodyParts.push(
    renderDataLabelsSvg({
      parsed,
      anchors,
      sliceLabels,
      chartBox: box,
      baseChartTextStyle,
      theme: context.theme,
      slideNumber: context.slideNumber,
      clipAllocator,
    }),
  );
  if (trendlines.labelsSvg !== "") {
    bodyParts.push(trendlines.labelsSvg);
  }

  // 5. Chart title
  if (parsed.title !== undefined && layout.titleBox !== undefined) {
    const titleObj =
      typeof parsed.title === "string" ? { text: parsed.title } : parsed.title;
    bodyParts.push(
      frameSvg(
        typeof parsed.title === "object" ? parsed.title : undefined,
        layout.titleBox,
      ),
    );
    bodyParts.push(
      renderChartTextSvg({
        text: titleObj.text,
        box: layout.titleBox,
        style: mergeChartTextStyle(baseChartTextStyle, titleObj.style),
        theme: context.theme,
        slideNumber: context.slideNumber,
        labelPath: "Chart.title",
        align: "center",
        verticalAlign: "middle",
        wrap: true,
        clipBox: layout.titleBox,
        clipAllocator,
      }),
    );
  }

  // 6. Legend
  if (
    parsed.legend !== undefined &&
    layout.legendBox !== undefined &&
    layout.measuredLegend !== undefined
  ) {
    bodyParts.push(frameSvg(parsed.legend, layout.legendBox));
    bodyParts.push(
      renderLegendSvg({
        paintFill,
        measured: layout.measuredLegend,
        position: parsed.legend.position,
        legendBox: layout.legendBox,
        style: mergeChartTextStyle(baseChartTextStyle, parsed.legend.style),
        theme: context.theme,
        slideNumber: context.slideNumber,
        clipAllocator,
      }),
    );
  }

  const defsXml =
    clipAllocator.defs.length > 0
      ? `<defs>${clipAllocator.defs.join("")}</defs>`
      : "";
  return {
    svg: `${defsXml}<g clip-path="url(#${outerClipId})">${bodyParts.join("")}</g>`,
  };
}
