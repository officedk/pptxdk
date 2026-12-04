import type { TextStyle } from "#/capabilities/shared/text-service.ts";
import type { Rect, ThemeContext } from "#/kernel/capability.ts";
import { hasVisibleDataLabels, mergeDataLabels } from "#chart/chart-labels.ts";
import type { ParsedChart, ParsedChartAxis } from "#chart/chart-model.ts";
import { formatAxisValue } from "#chart/chart-number-format.ts";
import type { ChartTextStyle, ChartFrameLayout } from "#chart/chart-schemas.ts";
import type { ChartDataLabelPosition } from "#chart/chart-types.ts";

import { measureOutsideEndColumnLabels } from "./data-labels.ts";
import {
  collectLegendEntries,
  measureLegend,
  type MeasuredLegend,
} from "./legend.ts";
import { resolveAxisCrossingNormalized } from "./scales.ts";
import {
  measureChartText,
  mergeChartTextStyle,
  resolveChartFontSizePixels,
} from "./text-render.ts";
import type { AxisScale, ChartLayoutResult } from "./types.ts";

export type ComputedChartLayout = ChartLayoutResult & {
  readonly measuredLegend?: MeasuredLegend;
};

type EdgeSide = "top" | "bottom" | "left" | "right";

function titleTextOf(title: NonNullable<ParsedChart["title"]>): {
  readonly text: string;
  readonly style?: ChartTextStyle | undefined;
} {
  return typeof title === "string" ? { text: title } : title;
}

export function resolveAxisLabelSide(
  axis: ParsedChartAxis,
  crossScale: AxisScale | undefined,
): EdgeSide | "interior" | "none" {
  const tickPos = axis.spec.tickLabelPosition ?? "nextTo";
  if (tickPos === "none") return "none";
  if (tickPos === "low") {
    return axis.direction === "horizontal" ? "bottom" : "left";
  }
  if (tickPos === "high") {
    return axis.direction === "horizontal" ? "top" : "right";
  }
  if (crossScale !== undefined) {
    const t = resolveAxisCrossingNormalized(axis, crossScale);
    if (t > 0.02 && t < 0.98) {
      return "interior";
    }
    if (axis.direction === "horizontal") {
      return t >= 0.98 ? "top" : "bottom";
    }
    return t >= 0.98 ? "right" : "left";
  }
  return axis.position;
}

export function resolveAxisTitleSide(
  axis: ParsedChartAxis,
  crossScale: AxisScale | undefined,
): EdgeSide {
  const labelSide = resolveAxisLabelSide(axis, crossScale);
  if (labelSide !== "none" && labelSide !== "interior") {
    return labelSide;
  }
  return axis.position;
}

/** Distance from the axis or protruding major tick to the tick label. */
export function resolveAxisLabelGap(
  axis: ParsedChartAxis,
  fontSizePx: number,
): number {
  const offset =
    axis.spec.kind === "category" ? (axis.spec.labelOffset ?? 100) / 100 : 1;
  return (fontSizePx / 4) * offset;
}

function hasOutsideEndHorizontalBarLabels(parsed: ParsedChart): {
  readonly barPos: boolean;
  readonly barNeg: boolean;
} {
  let barPos = false;
  let barNeg = false;
  for (const group of parsed.groups) {
    if (group.kind !== "bar") continue;
    for (const series of group.series) {
      const serLabels = mergeDataLabels(group.dataLabels, series.dataLabels);
      for (let i = 0; i < series.values.length; i += 1) {
        const val = series.values[i];
        if (val === null || val === undefined || !Number.isFinite(val))
          continue;
        const ptOverride = series.points?.[i]?.dataLabels;
        const eff = mergeDataLabels(serLabels, ptOverride);
        if (!hasVisibleDataLabels(group.kind, eff)) continue;
        const pos =
          eff.position ??
          (group.stacking === "clustered" ? "outsideEnd" : "center");
        if (pos !== "outsideEnd") continue;
        if (val < 0) barNeg = true;
        else barPos = true;
      }
    }
  }
  return { barPos, barNeg };
}

function hasPointDataLabels(parsed: ParsedChart): {
  readonly top: boolean;
  readonly bottom: boolean;
  readonly left: boolean;
  readonly right: boolean;
} {
  let top = false;
  let bottom = false;
  let left = false;
  let right = false;
  for (const group of parsed.groups) {
    let defaultPos: ChartDataLabelPosition;
    switch (group.kind) {
      case "line":
      case "stock":
        defaultPos = "top";
        break;
      case "area":
        defaultPos = "center";
        break;
      case "scatter":
      case "bubble":
        defaultPos = "right";
        break;
      case "column":
      case "bar":
      case "pie":
      case "doughnut":
      case "pieOfPie":
      case "barOfPie":
      case "radar":
        continue;
    }
    for (const series of group.series) {
      const serLabels = mergeDataLabels(group.dataLabels, series.dataLabels);
      const count = "x" in series ? series.x.length : series.values.length;
      for (let i = 0; i < count; i += 1) {
        const ptOverride = series.points?.[i]?.dataLabels;
        const eff = mergeDataLabels(serLabels, ptOverride);
        if (!hasVisibleDataLabels(group.kind, eff)) continue;
        const pos = eff.position ?? defaultPos;
        if (pos === "top") top = true;
        else if (pos === "bottom") bottom = true;
        else if (pos === "left") left = true;
        else if (pos === "right") right = true;
      }
    }
  }
  return { top, bottom, left, right };
}

export function computeChartLayout(options: {
  readonly parsed: ParsedChart;
  readonly box: Rect;
  readonly scales: ReadonlyMap<string, AxisScale>;
  readonly baseChartTextStyle: TextStyle | undefined;
  readonly baseFontSizePx: number;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
}): ComputedChartLayout {
  const {
    parsed,
    box,
    scales,
    baseChartTextStyle,
    baseFontSizePx,
    theme,
    slideNumber,
  } = options;

  const titleFrame =
    typeof parsed.title === "object" ? parsed.title : undefined;
  function manualBox(
    layout: ChartFrameLayout,
    measured: { width: number; height: number },
  ): Rect {
    return {
      x: box.x + layout.left,
      y: box.y + layout.top,
      width: layout.width ?? Math.min(measured.width, box.width - layout.left),
      height:
        layout.height ?? Math.min(measured.height, box.height - layout.top),
    };
  }
  function measureWidth(
    layout: ChartFrameLayout | undefined,
    fallback: number,
  ): number {
    return layout === undefined
      ? fallback
      : (layout.width ?? box.width - layout.left);
  }

  const legendEntries =
    parsed.legend !== undefined ? collectLegendEntries(parsed, theme) : [];

  const tableRows =
    parsed.dataTable === undefined ? 0 : parsed.series.length + 1;
  const tableStyle = mergeChartTextStyle(
    baseChartTextStyle,
    parsed.dataTable?.style,
  );
  const tableFont = resolveChartFontSizePixels(
    tableStyle?.fontSize ?? baseFontSizePx,
  );
  const desiredTableHeight = tableRows * (tableFont * 1.35 + 4);
  const desiredNameWidth =
    tableRows === 0
      ? 0
      : Math.max(
          0,
          ...parsed.series.map(
            (series) =>
              measureChartText({
                text: series.name,
                style: tableStyle,
                theme,
                slideNumber,
                labelPath: "Chart.dataTable.style",
              }).width,
          ),
        ) + (parsed.dataTable?.showKeys === false ? 4 : tableFont + 8);
  const plot = parsed.plotArea?.layout;
  if (plot !== undefined) {
    const plotRect: Rect = {
      x: box.x + plot.left,
      y: box.y + plot.top,
      width: plot.width,
      height: plot.height,
    };
    let titleBox: Rect | undefined;
    if (parsed.title !== undefined) {
      const topRoom = Math.max(0, plot.top - 4);
      const t = titleTextOf(parsed.title);
      const measured = measureChartText({
        text: t.text,
        style: mergeChartTextStyle(baseChartTextStyle, t.style),
        theme,
        slideNumber,
        labelPath: "Chart.title",
        availableWidth: measureWidth(
          titleFrame?.layout,
          Math.max(10, box.width - 16),
        ),
      });
      const h = Math.min(measured.height, Math.max(12, topRoom));
      titleBox =
        titleFrame?.layout === undefined
          ? {
              x: box.x + 8,
              y: box.y + 2,
              width: Math.max(10, box.width - 16),
              height: h,
            }
          : manualBox(titleFrame.layout, measured);
    }
    let measuredLegend: MeasuredLegend | undefined;
    let legendBox: Rect | undefined;
    if (
      parsed.legend !== undefined &&
      (legendEntries.length > 0 || parsed.legend.layout !== undefined)
    ) {
      measuredLegend = measureLegend({
        entries: legendEntries,
        position: parsed.legend.position,
        maxWidth: measureWidth(
          parsed.legend.layout,
          Math.max(20, box.width - 16),
        ),
        fontSizePx: baseFontSizePx,
        style: mergeChartTextStyle(baseChartTextStyle, parsed.legend.style),
        theme,
        slideNumber,
      });
      const bottomRoom = Math.max(
        14,
        box.height - (plot.top + plot.height) - 4,
      );
      if (parsed.legend.layout !== undefined) {
        legendBox = manualBox(parsed.legend.layout, measuredLegend);
      } else if (parsed.legend.position === "bottom") {
        legendBox = {
          x: box.x + 8,
          y: box.y + box.height - bottomRoom - 2,
          width: Math.max(10, box.width - 16),
          height: bottomRoom,
        };
      } else if (parsed.legend.position === "top") {
        legendBox = {
          x: box.x + 8,
          y: box.y + (titleBox ? titleBox.height + 4 : 2),
          width: Math.max(10, box.width - 16),
          height: Math.min(measuredLegend.height, Math.max(14, plot.top - 4)),
        };
      } else if (parsed.legend.position === "left") {
        legendBox = {
          x: box.x + 4,
          y: plotRect.y,
          width: Math.max(14, plot.left - 8),
          height: plotRect.height,
        };
      } else {
        const rightRoom = Math.max(
          14,
          box.width - (plot.left + plot.width) - 8,
        );
        legendBox = {
          x: plotRect.x + plotRect.width + 4,
          y: plotRect.y,
          width: rightRoom,
          height:
            parsed.legend.position === "topRight"
              ? Math.min(measuredLegend.height, plotRect.height)
              : plotRect.height,
        };
      }
    }

    const axisTitleBoxes = new Map<string, Rect>();
    const labelZones = new Map<
      string,
      {
        readonly side: EdgeSide;
        readonly depth: number;
        readonly offset: number;
      }
    >();
    for (const axis of parsed.axes) {
      if (axis.spec.visible === false) continue;
      const crossAxis = parsed.axes.find((a) => a.id === axis.crossAxisId);
      const crossScale = crossAxis ? scales.get(crossAxis.name) : undefined;
      const labelSide = resolveAxisLabelSide(axis, crossScale);
      if (labelSide !== "none" && labelSide !== "interior") {
        labelZones.set(axis.name, { side: labelSide, depth: 20, offset: 0 });
      }
      if (axis.spec.title !== undefined) {
        const titleSide = resolveAxisTitleSide(axis, crossScale);
        const t = titleTextOf(axis.spec.title);
        const titleStyle = mergeChartTextStyle(
          mergeChartTextStyle(baseChartTextStyle, axis.spec.style),
          t.style,
        );
        const titlePx = resolveChartFontSizePixels(titleStyle?.fontSize);
        const thickness = titlePx * 1.3;
        if (titleSide === "bottom") {
          axisTitleBoxes.set(axis.name, {
            x: plotRect.x,
            y: Math.min(
              box.y + box.height - thickness,
              plotRect.y + plotRect.height + 18,
            ),
            width: plotRect.width,
            height: thickness,
          });
        } else if (titleSide === "top") {
          axisTitleBoxes.set(axis.name, {
            x: plotRect.x,
            y: Math.max(box.y, plotRect.y - 18 - thickness),
            width: plotRect.width,
            height: thickness,
          });
        } else if (titleSide === "left") {
          axisTitleBoxes.set(axis.name, {
            x: Math.max(box.x, plotRect.x - 24 - thickness),
            y: plotRect.y,
            width: thickness,
            height: plotRect.height,
          });
        } else {
          axisTitleBoxes.set(axis.name, {
            x: Math.min(
              box.x + box.width - thickness,
              plotRect.x + plotRect.width + 24,
            ),
            y: plotRect.y,
            width: thickness,
            height: plotRect.height,
          });
        }
      }
    }

    const tableTop = Math.max(
      plotRect.y +
        plotRect.height +
        ([...labelZones.values()].some((zone) => zone.side === "bottom")
          ? 22
          : 0),
      ...[...axisTitleBoxes.values()]
        .filter((title) => title.y >= plotRect.y + plotRect.height)
        .map((title) => title.y + title.height),
    );
    let bottomLegend =
      parsed.legend?.position === "bottom" && parsed.legend.overlay !== true
        ? legendBox
        : undefined;
    if (tableRows && bottomLegend && measuredLegend && !parsed.legend?.layout) {
      const height = Math.min(bottomLegend.height, measuredLegend.height);
      bottomLegend = {
        ...bottomLegend,
        y: box.y + box.height - height,
        height,
      };
      legendBox = bottomLegend;
    }
    const tableHeight = Math.min(
      desiredTableHeight,
      Math.max(0, (bottomLegend?.y ?? box.y + box.height) - tableTop),
    );
    const nameWidth = Math.min(desiredNameWidth, plotRect.x - box.x);
    return {
      ...(tableRows
        ? {
            dataTableBox: {
              x: plotRect.x - nameWidth,
              y: tableTop,
              width: nameWidth + plotRect.width,
              height: tableHeight,
            },
          }
        : {}),
      plotRect,
      ...(titleBox === undefined ? {} : { titleBox }),
      ...(legendBox === undefined ? {} : { legendBox }),
      ...(measuredLegend === undefined ? {} : { measuredLegend }),
      axisTitleBoxes,
      labelZones,
    };
  }

  // Automatic layout
  const padX = Math.min(baseFontSizePx / 3, box.width * 0.025);
  const padY = Math.min(baseFontSizePx / 3, box.height * 0.025);
  const avail = {
    x: box.x + padX,
    y: box.y + padY,
    width: Math.max(4, box.width - 2 * padX),
    height: Math.max(4, box.height - 2 * padY),
  };

  let titleBox: Rect | undefined;
  if (parsed.title !== undefined) {
    const t = titleTextOf(parsed.title);
    const titleStyle = mergeChartTextStyle(baseChartTextStyle, t.style);
    const measured = measureChartText({
      text: t.text,
      style: titleStyle,
      theme,
      slideNumber,
      labelPath: "Chart.title",
      availableWidth: measureWidth(titleFrame?.layout, avail.width),
    });
    const gap = Math.min(6, avail.height * 0.03);
    const maxTitleH = Math.max(4, avail.height * 0.25);
    const h = Math.min(measured.height, maxTitleH);
    titleBox =
      titleFrame?.layout === undefined
        ? {
            x: avail.x,
            y: avail.y,
            width: avail.width,
            height: h,
          }
        : manualBox(titleFrame.layout, measured);
    const consume =
      titleFrame?.overlay === true
        ? 0
        : Math.max(
            0,
            Math.min(
              titleBox.y + titleBox.height - avail.y + gap,
              avail.height - 4,
            ),
          );
    avail.y += consume;
    avail.height = Math.max(4, avail.height - consume);
  }

  let measuredLegend: MeasuredLegend | undefined;
  let legendBox: Rect | undefined;
  if (
    parsed.legend !== undefined &&
    (legendEntries.length > 0 || parsed.legend.layout !== undefined)
  ) {
    const pos = parsed.legend.position;
    measuredLegend = measureLegend({
      entries: legendEntries,
      position: pos,
      maxWidth: measureWidth(parsed.legend.layout, avail.width),
      fontSizePx: baseFontSizePx,
      style: mergeChartTextStyle(baseChartTextStyle, parsed.legend.style),
      theme,
      slideNumber,
    });
    const gap = Math.min(6, Math.min(avail.width, avail.height) * 0.03);
    if (parsed.legend.layout !== undefined) {
      legendBox = manualBox(parsed.legend.layout, measuredLegend);
    } else if (pos === "top" || pos === "bottom") {
      const h = Math.min(
        measuredLegend.height,
        Math.max(4, avail.height * 0.28),
      );
      legendBox = {
        x: avail.x,
        y: pos === "top" ? avail.y : avail.y + avail.height - h,
        width: avail.width,
        height: h,
      };
    } else {
      const w = Math.min(measuredLegend.width, Math.max(4, avail.width * 0.32));
      legendBox = {
        x: pos === "left" ? avail.x : avail.x + avail.width - w,
        y: avail.y,
        width: w,
        height:
          pos === "topRight"
            ? Math.min(measuredLegend.height, Math.max(4, avail.height * 0.5))
            : avail.height,
      };
    }
    if (parsed.legend.overlay !== true) {
      if (pos === "top" || pos === "bottom") {
        const occupied =
          pos === "top"
            ? legendBox.y + legendBox.height - avail.y
            : avail.y + avail.height - legendBox.y;
        const consume = Math.max(0, Math.min(occupied + gap, avail.height - 4));
        if (pos === "top") avail.y += consume;
        avail.height -= consume;
      } else {
        const occupied =
          pos === "left"
            ? legendBox.x + legendBox.width - avail.x
            : avail.x + avail.width - legendBox.x;
        const consume = Math.max(0, Math.min(occupied + gap, avail.width - 4));
        if (pos === "left") avail.x += consume;
        avail.width -= consume;
      }
    }
  }

  const tableHeight = Math.min(desiredTableHeight, avail.height * 0.55);
  avail.height -= tableHeight;
  const tableTop = avail.y + avail.height;
  // Reserve edge space for axes ticks, tick marks, and axis titles.
  const AXIS_TITLE_GAP = 6;
  const AXIS_TITLE_BOX_PAD = 4;
  const VERTICAL_VALUE_LABEL_PAD = 4;
  const edges: Record<EdgeSide, number> = {
    top: 0,
    bottom: 0,
    left: 0,
    right: 0,
  };
  const overhang: Record<EdgeSide, number> = {
    top: 0,
    bottom: 0,
    left: 0,
    right: 0,
  };
  const labelDepths = new Map<
    string,
    { readonly side: EdgeSide; readonly depth: number; readonly offset: number }
  >();
  const addLabelZone = (
    axisName: string,
    side: EdgeSide,
    depth: number,
  ): void => {
    const existing = edges[side];
    const offset = existing > 0 ? existing + 2 : 0;
    edges[side] = offset + depth;
    labelDepths.set(axisName, { side, depth, offset });
  };
  const pendingTitles: {
    readonly axis: ParsedChartAxis;
    readonly side: EdgeSide;
    readonly text: string;
    readonly style: TextStyle | undefined;
  }[] = [];

  for (const axis of parsed.axes) {
    if (axis.spec.visible === false) continue;
    const scale = scales.get(axis.name);
    if (scale === undefined) continue;
    const crossAxis = parsed.axes.find((a) => a.id === axis.crossAxisId);
    const crossScale = crossAxis ? scales.get(crossAxis.name) : undefined;
    const labelSide = resolveAxisLabelSide(axis, crossScale);
    const axisTextStyle = mergeChartTextStyle(
      baseChartTextStyle,
      axis.spec.style,
    );
    const tickProtrusion =
      axis.spec.majorTickMark === "out" || axis.spec.majorTickMark === "cross"
        ? 4
        : 0;
    const labelGap = resolveAxisLabelGap(
      axis,
      resolveChartFontSizePixels(axisTextStyle?.fontSize ?? baseFontSizePx),
    );

    if (labelSide !== "none" && labelSide !== "interior") {
      if (scale.kind === "value") {
        const formattedTicks = scale.majorTicks.map((v) =>
          formatAxisValue(v, scale.numberFormat, scale.axis.spec.displayUnits),
        );
        let maxW = 0;
        let maxH = 0;
        let firstW = 0;
        let lastW = 0;
        for (let i = 0; i < formattedTicks.length; i += 1) {
          const text = formattedTicks[i]!;
          const m = measureChartText({
            text,
            style: axisTextStyle,
            theme,
            slideNumber,
            labelPath: `Chart.axes.${axis.name}.style`,
          });
          if (i === 0) firstW = m.width;
          if (i === formattedTicks.length - 1) lastW = m.width;
          maxW = Math.max(maxW, m.width);
          maxH = Math.max(maxH, m.height);
        }
        if (axis.direction === "horizontal") {
          const depth = Math.ceil(maxH) + labelGap + tickProtrusion;
          addLabelZone(axis.name, labelSide, depth);
          const leftTickW = scale.reversed ? lastW : firstW;
          const rightTickW = scale.reversed ? firstW : lastW;
          overhang.left = Math.max(
            overhang.left,
            Math.min(Math.ceil(leftTickW / 2) + 2, avail.width * 0.15),
          );
          overhang.right = Math.max(
            overhang.right,
            Math.min(Math.ceil(rightTickW / 2) + 2, avail.width * 0.15),
          );
        } else {
          const depth = Math.min(
            Math.ceil(maxW) +
              VERTICAL_VALUE_LABEL_PAD +
              labelGap +
              tickProtrusion,
            avail.width * 0.42,
          );
          addLabelZone(axis.name, labelSide, depth);
          const singleLineH =
            maxH > 0
              ? maxH
              : measureChartText({
                  text: "",
                  style: axisTextStyle,
                  theme,
                  slideNumber,
                  labelPath: `Chart.axes.${axis.name}.style`,
                }).height;
          const vOverhang = Math.min(
            Math.ceil(singleLineH / 2) + 2,
            avail.height * 0.15,
          );
          overhang.top = Math.max(overhang.top, vOverhang);
          overhang.bottom = Math.max(overhang.bottom, vOverhang);
        }
      } else {
        let maxW = 0;
        let maxH = 0;
        let firstW = 0;
        let lastW = 0;
        const skip =
          axis.spec.kind === "category" ? (axis.spec.tickLabelSkip ?? 1) : 1;
        const estSlot = Math.max(
          12,
          ((avail.width * 0.8) / Math.max(1, scale.categories.length)) * skip,
        );
        for (let i = 0; i < scale.categories.length; i += skip) {
          const cat = scale.categories[i]!;
          const m = measureChartText({
            text: cat,
            style: axisTextStyle,
            theme,
            slideNumber,
            labelPath: `Chart.axes.${axis.name}.style`,
            ...(axis.direction === "horizontal"
              ? { availableWidth: estSlot }
              : {}),
          });
          if (i === 0) firstW = m.width;
          if (i === scale.categories.length - 1) lastW = m.width;
          maxW = Math.max(maxW, m.width);
          maxH = Math.max(maxH, m.height);
        }
        if (axis.direction === "horizontal") {
          const singleLineH = measureChartText({
            text: "",
            style: axisTextStyle,
            theme,
            slideNumber,
            labelPath: `Chart.axes.${axis.name}.style`,
          }).height;
          const cappedH = Math.min(
            maxH,
            singleLineH * 2.2,
            avail.height * 0.25,
          );
          const depth = cappedH + labelGap + tickProtrusion;
          addLabelZone(axis.name, labelSide, depth);
          if (scale.crossBetween === "midCat" && scale.categories.length > 1) {
            const leftCatW = scale.reversed ? lastW : firstW;
            const rightCatW = scale.reversed ? firstW : lastW;
            overhang.left = Math.max(
              overhang.left,
              Math.min(Math.ceil(leftCatW / 2) + 2, avail.width * 0.15),
            );
            overhang.right = Math.max(
              overhang.right,
              Math.min(Math.ceil(rightCatW / 2) + 2, avail.width * 0.15),
            );
          }
        } else {
          const depth = Math.min(
            Math.ceil(maxW) +
              VERTICAL_VALUE_LABEL_PAD +
              labelGap +
              tickProtrusion,
            avail.width * 0.34,
          );
          addLabelZone(axis.name, labelSide, depth);
          if (scale.crossBetween === "midCat" && scale.categories.length > 1) {
            const vOverhang = Math.min(
              Math.ceil(maxH / 2) + 2,
              avail.height * 0.15,
            );
            overhang.top = Math.max(overhang.top, vOverhang);
            overhang.bottom = Math.max(overhang.bottom, vOverhang);
          }
        }
      }
    } else if (tickProtrusion > 0) {
      overhang[axis.position] = Math.max(
        overhang[axis.position],
        tickProtrusion,
      );
    }

    if (axis.spec.title !== undefined) {
      const titleSide = resolveAxisTitleSide(axis, crossScale);
      const t = titleTextOf(axis.spec.title);
      const titleStyle = mergeChartTextStyle(axisTextStyle, t.style);
      pendingTitles.push({
        axis,
        side: titleSide,
        text: t.text,
        style: titleStyle,
      });
    }
  }

  // Merge cross-axis end-label overhangs after all label zone offsets are fixed,
  // so perpendicular overhangs never shift labelZones into axis titles or frame edges.
  for (const side of ["top", "bottom", "left", "right"] as const) {
    edges[side] = Math.max(edges[side], overhang[side]);
  }

  edges.left = Math.max(
    edges.left,
    Math.min(desiredNameWidth, avail.width * 0.35),
  );
  // Reserve outer band for axis titles beyond label bands.
  // Converge available length in up to 3 passes so wrapped horizontal/vertical titles
  // reflect the resulting plotRect width and height.
  const axisTitleBoxes = new Map<string, Rect>();
  const titleEdgeOffset: Record<EdgeSide, number> = {
    top: edges.top,
    bottom: edges.bottom,
    left: edges.left,
    right: edges.right,
  };
  let axisTitleSpecs: {
    readonly axis: ParsedChartAxis;
    readonly side: EdgeSide;
    readonly thickness: number;
  }[] = [];

  if (pendingTitles.length > 0) {
    let estEdges = { ...titleEdgeOffset };
    for (let pass = 0; pass < 3; pass += 1) {
      const estPlotW = Math.max(
        24,
        avail.width - estEdges.left - estEdges.right,
      );
      const estPlotH = Math.max(
        24,
        avail.height - estEdges.top - estEdges.bottom,
      );
      const nextSpecs = pendingTitles.map((item) => {
        const horizontalSide = item.side === "top" || item.side === "bottom";
        const m = measureChartText({
          text: item.text,
          style: item.style,
          theme,
          slideNumber,
          labelPath: `Chart.axes.${item.axis.name}.title`,
          availableWidth: horizontalSide ? estPlotW : estPlotH,
          rotationDegrees: item.axis.titleRotationDegrees,
        });
        return {
          axis: item.axis,
          side: item.side,
          thickness:
            Math.ceil(horizontalSide ? m.height : m.width) + AXIS_TITLE_BOX_PAD,
        };
      });
      const nextEdges = { ...titleEdgeOffset };
      for (const item of nextSpecs) {
        nextEdges[item.side] += AXIS_TITLE_GAP + item.thickness;
      }
      const converged =
        axisTitleSpecs.length === nextSpecs.length &&
        nextSpecs.every(
          (spec, idx) => spec.thickness === axisTitleSpecs[idx]?.thickness,
        );
      axisTitleSpecs = nextSpecs;
      estEdges = nextEdges;
      if (converged) break;
    }
    for (const side of ["top", "bottom", "left", "right"] as const) {
      edges[side] = estEdges[side];
    }
  }

  // Reserve space for outside labels on horizontal bars and edge-adjacent data points.
  const outside = hasOutsideEndHorizontalBarLabels(parsed);
  const pointLabels = hasPointDataLabels(parsed);
  if (pointLabels.top) {
    edges.top = Math.max(
      edges.top,
      Math.min(baseFontSizePx * 1.4, avail.height * 0.16),
    );
  }
  if (pointLabels.bottom) {
    edges.bottom = Math.max(
      edges.bottom,
      Math.min(baseFontSizePx * 1.4, avail.height * 0.16),
    );
  }
  if (outside.barPos || pointLabels.right) {
    edges.right = Math.max(
      edges.right,
      Math.min(baseFontSizePx * 2.5, avail.width * 0.16),
    );
  }
  if (outside.barNeg || pointLabels.left) {
    edges.left = Math.max(
      edges.left,
      Math.min(baseFontSizePx * 2.5, avail.width * 0.16),
    );
  }

  // Ensure a small visual breathing room on edges without labels/titles.
  for (const side of ["top", "bottom", "left", "right"] as const) {
    if (edges[side] === 0) {
      edges[side] = Math.min(
        6,
        (side === "left" || side === "right" ? avail.width : avail.height) *
          0.03,
      );
    }
  }

  const columnLabelMargins = measureOutsideEndColumnLabels({
    parsed,
    scales,
    plotHeight: Math.max(4, avail.height - edges.top - edges.bottom),
    baseChartTextStyle,
    theme,
    slideNumber,
  });
  edges.top = Math.max(edges.top, columnLabelMargins.top);
  edges.bottom = Math.max(edges.bottom, columnLabelMargins.bottom);

  // Proportional safety cap for compact frames so plotRect always has positive dimensions.
  const maxHorizSum = Math.max(0, avail.width - 4);
  const rawHorizSum = edges.left + edges.right;
  const hRatio =
    rawHorizSum > maxHorizSum && rawHorizSum > 0
      ? maxHorizSum / rawHorizSum
      : 1;
  if (hRatio < 1) {
    edges.left *= hRatio;
    edges.right *= hRatio;
    titleEdgeOffset.left *= hRatio;
    titleEdgeOffset.right *= hRatio;
  }
  const maxVertSum = Math.max(0, avail.height - 4);
  const rawVertSum = edges.top + edges.bottom;
  const vRatio =
    rawVertSum > maxVertSum && rawVertSum > 0 ? maxVertSum / rawVertSum : 1;
  if (vRatio < 1) {
    edges.top *= vRatio;
    edges.bottom *= vRatio;
    titleEdgeOffset.top *= vRatio;
    titleEdgeOffset.bottom *= vRatio;
  }

  const plotRect: Rect = {
    x: avail.x + edges.left,
    y: avail.y + edges.top,
    width: Math.max(4, avail.width - edges.left - edges.right),
    height: Math.max(4, avail.height - edges.top - edges.bottom),
  };

  // Position axis title boxes around plotRect with explicit clearance from label bands.
  const titleCursors: Record<EdgeSide, number> = {
    top: plotRect.y - titleEdgeOffset.top,
    bottom: plotRect.y + plotRect.height + titleEdgeOffset.bottom,
    left: plotRect.x - titleEdgeOffset.left,
    right: plotRect.x + plotRect.width + titleEdgeOffset.right,
  };
  const hTitleGap = AXIS_TITLE_GAP * hRatio;
  const vTitleGap = AXIS_TITLE_GAP * vRatio;
  for (const item of axisTitleSpecs) {
    if (item.side === "top") {
      const th = item.thickness * vRatio;
      const y = titleCursors.top - vTitleGap - th;
      axisTitleBoxes.set(item.axis.name, {
        x: plotRect.x,
        y,
        width: plotRect.width,
        height: th,
      });
      titleCursors.top = y;
    } else if (item.side === "bottom") {
      const th = item.thickness * vRatio;
      const y = titleCursors.bottom + vTitleGap;
      axisTitleBoxes.set(item.axis.name, {
        x: plotRect.x,
        y,
        width: plotRect.width,
        height: th,
      });
      titleCursors.bottom = y + th;
    } else if (item.side === "left") {
      const tw = item.thickness * hRatio;
      const x = titleCursors.left - hTitleGap - tw;
      axisTitleBoxes.set(item.axis.name, {
        x,
        y: plotRect.y,
        width: tw,
        height: plotRect.height,
      });
      titleCursors.left = x;
    } else {
      const tw = item.thickness * hRatio;
      const x = titleCursors.right + hTitleGap;
      axisTitleBoxes.set(item.axis.name, {
        x,
        y: plotRect.y,
        width: tw,
        height: plotRect.height,
      });
      titleCursors.right = x + tw;
    }
  }

  return {
    ...(tableRows
      ? {
          dataTableBox: {
            x: avail.x,
            y: tableTop,
            width: plotRect.x + plotRect.width - avail.x,
            height: tableHeight,
          },
        }
      : {}),
    plotRect,
    ...(titleBox === undefined ? {} : { titleBox }),
    ...(legendBox === undefined ? {} : { legendBox }),
    ...(measuredLegend === undefined ? {} : { measuredLegend }),
    axisTitleBoxes,
    labelZones: labelDepths,
  };
}
