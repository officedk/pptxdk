import type { Rect, ThemeContext } from "#/kernel/capability.ts";
import { solidChartColor } from "#chart/chart-fill.ts";
import type { ParsedAreaGroup, ParsedLineGroup } from "#chart/chart-model.ts";
import type { ChartDisplayBlanksAs } from "#chart/chart-types.ts";
import {
  renderStyledLineRun,
  resolvePointSegmentStroke,
  type Point2D,
} from "#chart/preview/line-path.ts";
import {
  renderMarkerSvg,
  resolveEffectiveMarker,
  type ResolvedMarker,
} from "#chart/preview/markers.ts";
import {
  chartAccentSlot,
  type ChartFillPainter,
  resolveChartLineStroke,
  resolveSeriesColor,
  strokeAttrs,
  type ResolvedStroke,
} from "#chart/preview/style.ts";
import type {
  AxisScale,
  PlottedCartesianPointAnchor,
} from "#chart/preview/types.ts";

import { renderCategoryAnalysis } from "../../preview/analysis-lines.ts";
import { resolveAxisCrossingScreen } from "../../preview/scales.ts";

type LinePlottedNode = Point2D & {
  readonly pointIndex: number;
  readonly marker: ResolvedMarker | undefined;
  readonly segmentStroke: ResolvedStroke;
};

function renderLineGroup(options: {
  readonly group: ParsedLineGroup;
  readonly paintFill: ChartFillPainter;
  readonly groupIndex: number;
  readonly scales: ReadonlyMap<string, AxisScale>;
  readonly plotRect: Rect;
  readonly displayBlanksAs: ChartDisplayBlanksAs | undefined;
  readonly theme: ThemeContext;
}): {
  readonly svg: string;
  readonly anchors: readonly PlottedCartesianPointAnchor[];
} {
  const { group, groupIndex, scales, plotRect, displayBlanksAs, theme } =
    options;
  const catScale = scales.get(group.axes.category.name);
  const valScale = scales.get(group.axes.value.name);
  if (catScale?.kind !== "category" || valScale?.kind !== "value") {
    return { svg: "", anchors: [] };
  }

  const categories = group.data.categories;
  const seriesCount = group.series.length;
  if (categories.length === 0 || seriesCount === 0) {
    return { svg: "", anchors: [] };
  }

  const isStacked = group.stacking !== "standard";
  const isPercent = group.stacking === "percent";
  const effectiveBlanks: ChartDisplayBlanksAs = isStacked
    ? "zero"
    : (displayBlanksAs ?? "gap");

  const percentTotals: number[] = isPercent
    ? categories.map((_, catIdx) => {
        let sum = 0;
        for (const s of group.series) {
          const v = s.values[catIdx];
          if (v !== null && v !== undefined && Number.isFinite(v)) {
            sum += Math.abs(v);
          }
        }
        return sum;
      })
    : [];

  const posAcc = Array.from({ length: categories.length }, () => 0);
  const negAcc = Array.from({ length: categories.length }, () => 0);

  const parts: string[] = [];
  const anchors: PlottedCartesianPointAnchor[] = [];

  for (let s = 0; s < seriesCount; s += 1) {
    const series = group.series[s]!;
    const baseStroke = resolveChartLineStroke(series.line, theme, {
      color:
        solidChartColor(series.color) ?? chartAccentSlot(series.seriesIndex),
      width: 2,
    })!;

    const runs: LinePlottedNode[][] = [];
    let currentRun: LinePlottedNode[] = [];
    const markerQueue: {
      readonly x: number;
      readonly y: number;
      readonly marker: ResolvedMarker | undefined;
      readonly isolated: boolean;
    }[] = [];

    for (let catIdx = 0; catIdx < categories.length; catIdx += 1) {
      const raw = series.values[catIdx];
      const isMissing =
        raw === null || raw === undefined || !Number.isFinite(raw);

      let plotted: number | undefined;
      let percent: number | undefined;

      if (isMissing) {
        if (effectiveBlanks === "zero") {
          plotted = 0;
        } else if (effectiveBlanks === "span") {
          continue;
        } else {
          if (currentRun.length > 0) {
            runs.push(currentRun);
            currentRun = [];
          }
          continue;
        }
      } else {
        if (isPercent) {
          const totalAbs = percentTotals[catIdx] ?? 0;
          plotted = totalAbs === 0 ? 0 : raw / totalAbs;
          percent = totalAbs === 0 ? 0 : Math.abs(raw) / totalAbs;
        } else {
          plotted = raw;
        }
      }

      let stackedVal = plotted;
      if (isStacked) {
        if (plotted >= 0) {
          posAcc[catIdx] = (posAcc[catIdx] ?? 0) + plotted;
          stackedVal = posAcc[catIdx]!;
        } else {
          negAcc[catIdx] = (negAcc[catIdx] ?? 0) + plotted;
          stackedVal = negAcc[catIdx]!;
        }
      }

      if (valScale.logBase !== undefined && stackedVal <= 0) {
        if (effectiveBlanks === "gap" && currentRun.length > 0) {
          runs.push(currentRun);
          currentRun = [];
        }
        continue;
      }

      const x = catScale.indexToScreen(catIdx, plotRect);
      const y = valScale.valueToScreen(stackedVal, plotRect);

      const point = series.points?.[catIdx];
      const marker = resolveEffectiveMarker({
        groupDefaultEnabled: false,
        seriesMarker: series.marker,
        pointMarker: point?.marker,
        seriesColor: solidChartColor(series.color),
        pointColor: solidChartColor(point?.color),
        seriesIndex: group.varyColors ? catIdx : series.seriesIndex,
        theme,
      });

      const segmentStroke = resolvePointSegmentStroke({
        pointLine: point?.line,
        pointColor:
          solidChartColor(point?.color) ??
          (group.varyColors &&
          series.line?.color === undefined &&
          solidChartColor(series.color) === undefined
            ? chartAccentSlot(catIdx)
            : undefined),
        seriesLine: series.line,
        seriesColor: solidChartColor(series.color),
        seriesIndex: series.seriesIndex,
        baseStroke,
        theme,
      });

      currentRun.push({
        x,
        y,
        pointIndex: catIdx,
        marker,
        segmentStroke,
      });

      if (!isMissing) {
        anchors.push({
          kind: "point",
          groupIndex,
          seriesIndex: series.seriesIndex,
          groupSeriesIndex: s,
          pointIndex: catIdx,
          value: raw,
          plottedValue: stackedVal,
          category: categories[catIdx] ?? "",
          seriesName: series.name,
          x,
          y,
          ...(marker === undefined ? {} : { markerRadius: marker.radius }),
          ...(percent === undefined ? {} : { percent }),
        });
      }
    }

    if (currentRun.length > 0) {
      runs.push(currentRun);
    }

    for (const run of runs) {
      if (run.length >= 2) {
        parts.push(
          renderStyledLineRun({
            run,
            smooth: series.smooth === true,
            baseStroke,
            segmentStrokeOf: (pt) => pt.segmentStroke,
          }),
        );
      }
      for (const node of run) {
        markerQueue.push({
          x: node.x,
          y: node.y,
          marker: node.marker,
          isolated: run.length === 1,
        });
      }
    }

    for (const item of markerQueue) {
      if (item.marker !== undefined) {
        parts.push(
          renderMarkerSvg(item.x, item.y, item.marker, options.paintFill),
        );
      } else if (item.isolated) {
        // Isolated valid point in gap mode without a marker renders a minimal dot so it stays visible.
        const dotColor = resolveSeriesColor(
          series.line?.color ?? solidChartColor(series.color),
          series.seriesIndex,
          theme,
        );
        parts.push(
          `<circle cx="${item.x}" cy="${item.y}" r="${Math.max(1.5, baseStroke.width * 0.75)}" fill="#${dotColor.hex}" fill-opacity="${dotColor.alpha ?? 1}"/>`,
        );
      }
    }
  }

  return { svg: parts.join(""), anchors };
}

type AreaRunNode = Point2D & {
  readonly pointIndex: number;
  readonly rawValue: number;
  readonly isMissing: boolean;
  readonly percent?: number;
};

function renderAreaGroup(options: {
  readonly group: ParsedAreaGroup;
  readonly paintFill: ChartFillPainter;
  readonly groupIndex: number;
  readonly scales: ReadonlyMap<string, AxisScale>;
  readonly plotRect: Rect;
  readonly displayBlanksAs: ChartDisplayBlanksAs | undefined;
  readonly theme: ThemeContext;
}): {
  readonly svg: string;
  readonly anchors: readonly PlottedCartesianPointAnchor[];
} {
  const { group, groupIndex, scales, plotRect, displayBlanksAs, theme } =
    options;
  const catScale = scales.get(group.axes.category.name);
  const valScale = scales.get(group.axes.value.name);
  if (catScale?.kind !== "category" || valScale?.kind !== "value") {
    return { svg: "", anchors: [] };
  }

  const categories = group.data.categories;
  const seriesCount = group.series.length;
  if (categories.length === 0 || seriesCount === 0) {
    return { svg: "", anchors: [] };
  }

  const isStacked = group.stacking !== "standard";
  const isPercent = group.stacking === "percent";
  const effectiveBlanks: "gap" | "zero" =
    isStacked || displayBlanksAs === "zero" ? "zero" : "gap";

  const percentTotals: number[] = isPercent
    ? categories.map((_, catIdx) => {
        let sum = 0;
        for (const s of group.series) {
          const v = s.values[catIdx];
          if (v !== null && v !== undefined && Number.isFinite(v)) {
            sum += Math.abs(v);
          }
        }
        return sum;
      })
    : [];

  const posAcc = Array.from({ length: categories.length }, () => 0);
  const negAcc = Array.from({ length: categories.length }, () => 0);

  const parts: string[] = [];
  const anchors: PlottedCartesianPointAnchor[] = [];
  const baseY = valScale.zeroScreen(plotRect);

  for (let s = 0; s < seriesCount; s += 1) {
    const series = group.series[s]!;
    const fill = options.paintFill(
      series.color ?? chartAccentSlot(series.seriesIndex),
    );
    const stroke =
      series.line === undefined
        ? undefined
        : resolveChartLineStroke(series.line, theme, {
            color: "dk1",
            width: 1,
          });
    const strokeAttr = stroke === undefined ? "" : ` ${strokeAttrs(stroke)}`;
    const fillAttr = `fill="${fill.paint}" fill-opacity="${fill.opacity}"`;

    if (!isStacked) {
      const runs: AreaRunNode[][] = [];
      let currentRun: AreaRunNode[] = [];

      for (let catIdx = 0; catIdx < categories.length; catIdx += 1) {
        const raw = series.values[catIdx];
        const isMissing =
          raw === null || raw === undefined || !Number.isFinite(raw);
        if (isMissing && effectiveBlanks === "gap") {
          if (currentRun.length > 0) {
            runs.push(currentRun);
            currentRun = [];
          }
          continue;
        }
        const plotted = isMissing ? 0 : raw;
        if (valScale.logBase !== undefined && plotted <= 0) {
          if (currentRun.length > 0) {
            runs.push(currentRun);
            currentRun = [];
          }
          continue;
        }
        const x = catScale.indexToScreen(catIdx, plotRect);
        const y = valScale.valueToScreen(plotted, plotRect);
        currentRun.push({
          x,
          y,
          pointIndex: catIdx,
          rawValue: plotted,
          isMissing,
        });
      }
      if (currentRun.length > 0) runs.push(currentRun);

      for (const run of runs) {
        if (run.length >= 2) {
          const first = run[0]!;
          const last = run[run.length - 1]!;
          const topSegs = run.map((pt) => `L${pt.x} ${pt.y}`).join("");
          parts.push(
            `<path d="M${first.x} ${baseY}${topSegs}L${last.x} ${baseY}Z" ${fillAttr}${strokeAttr} stroke-linejoin="round"/>`,
          );
        } else if (run.length === 1 && stroke !== undefined) {
          const pt = run[0]!;
          parts.push(
            `<path d="M${pt.x} ${baseY}V${pt.y}" fill="none" ${strokeAttrs(stroke)}/>`,
          );
        }
        for (const node of run) {
          if (!node.isMissing) {
            anchors.push({
              kind: "point",
              groupIndex,
              seriesIndex: series.seriesIndex,
              groupSeriesIndex: s,
              pointIndex: node.pointIndex,
              value: node.rawValue,
              category: categories[node.pointIndex] ?? "",
              seriesName: series.name,
              x: node.x,
              y: node.y,
            });
          }
        }
      }
    } else {
      const topPts: Point2D[] = [];
      const botPts: Point2D[] = [];

      for (let catIdx = 0; catIdx < categories.length; catIdx += 1) {
        const raw = series.values[catIdx];
        const isMissing =
          raw === null || raw === undefined || !Number.isFinite(raw);
        let plotted: number;
        let percent: number | undefined;
        if (isMissing) {
          plotted = 0;
        } else if (isPercent) {
          const totalAbs = percentTotals[catIdx] ?? 0;
          plotted = totalAbs === 0 ? 0 : raw / totalAbs;
          percent = totalAbs === 0 ? 0 : Math.abs(raw) / totalAbs;
        } else {
          plotted = raw;
        }

        let botVal: number;
        let topVal: number;
        if (plotted >= 0) {
          botVal = posAcc[catIdx] ?? 0;
          topVal = botVal + plotted;
          posAcc[catIdx] = topVal;
        } else {
          botVal = negAcc[catIdx] ?? 0;
          topVal = botVal + plotted;
          negAcc[catIdx] = topVal;
        }

        if (valScale.logBase !== undefined && topVal <= 0) {
          continue;
        }
        const safeBotVal =
          valScale.logBase !== undefined
            ? Math.max(valScale.min, botVal)
            : botVal;

        const x = catScale.indexToScreen(catIdx, plotRect);
        const topY = valScale.valueToScreen(topVal, plotRect);
        const botY = valScale.valueToScreen(safeBotVal, plotRect);
        topPts.push({ x, y: topY });
        botPts.push({ x, y: botY });

        if (!isMissing) {
          anchors.push({
            kind: "point",
            groupIndex,
            seriesIndex: series.seriesIndex,
            groupSeriesIndex: s,
            pointIndex: catIdx,
            value: raw,
            plottedValue: topVal,
            category: categories[catIdx] ?? "",
            seriesName: series.name,
            x,
            y: topY,
            ...(percent === undefined ? {} : { percent }),
          });
        }
      }

      if (topPts.length >= 2) {
        const firstTop = topPts[0]!;
        const topCmds = topPts
          .slice(1)
          .map((pt) => `L${pt.x} ${pt.y}`)
          .join("");
        const botCmds = botPts
          .toReversed()
          .map((pt) => `L${pt.x} ${pt.y}`)
          .join("");
        parts.push(
          `<path d="M${firstTop.x} ${firstTop.y}${topCmds}${botCmds}Z" ${fillAttr}${strokeAttr} stroke-linejoin="round"/>`,
        );
      }
    }
  }

  return { svg: parts.join(""), anchors };
}

export function renderLineOrAreaGroup(options: {
  readonly group: ParsedLineGroup | ParsedAreaGroup;
  readonly paintFill: ChartFillPainter;
  readonly groupIndex: number;
  readonly scales: ReadonlyMap<string, AxisScale>;
  readonly plotRect: Rect;
  readonly displayBlanksAs: ChartDisplayBlanksAs | undefined;
  readonly theme: ThemeContext;
}): {
  readonly svg: string;
  readonly anchors: readonly PlottedCartesianPointAnchor[];
} {
  const { group } = options;
  const rendered =
    group.kind === "line"
      ? renderLineGroup({ ...options, group })
      : renderAreaGroup({ ...options, group });
  const domain = options.scales.get(group.axes.category.name);
  const values = options.scales.get(group.axes.value.name);
  if (domain?.kind !== "category" || values?.kind !== "value") return rendered;
  const analysis = renderCategoryAnalysis({
    ...group,
    anchors: rendered.anchors,
    seriesCount: group.series.length,
    crossing: resolveAxisCrossingScreen(
      group.axes.category,
      values,
      options.plotRect,
    ),
    slotWidth: domain.slotSpan(options.plotRect),
    theme: options.theme,
    paintFill: options.paintFill,
  });
  return {
    anchors: rendered.anchors,
    svg:
      group.kind === "area" ? rendered.svg + analysis : analysis + rendered.svg,
  };
}
