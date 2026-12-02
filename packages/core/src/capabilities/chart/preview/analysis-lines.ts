import type { ThemeContext } from "#/kernel/capability.ts";

import type { ChartAnalysisLine, ChartUpDownBars } from "../analysis-lines.ts";
import {
  resolveChartLineStroke,
  strokeAttrs,
  type ChartFillPainter,
} from "./style.ts";
import type { PlottedCartesianPointAnchor } from "./types.ts";

/** Reuse the plotted positions so calendar spacing, reversed axes, stacking and log domains agree with the series. */
export function renderCategoryAnalysis(options: {
  readonly anchors: readonly Pick<
    PlottedCartesianPointAnchor,
    "x" | "y" | "value" | "plottedValue" | "pointIndex" | "groupSeriesIndex"
  >[];
  readonly seriesCount: number;
  readonly crossing: number;
  readonly slotWidth: number;
  readonly theme: ThemeContext;
  readonly paintFill: ChartFillPainter;
  readonly dropLines?: ChartAnalysisLine | undefined;
  readonly hiLowLines?: ChartAnalysisLine | undefined;
  readonly upDownBars?: boolean | ChartUpDownBars | undefined;
}): string {
  const { dropLines, hiLowLines, upDownBars, theme } = options;
  if (!dropLines && !hiLowLines && !upDownBars) return "";
  const drop = dropLines && resolveChartLineStroke(dropLines, theme);
  const range = hiLowLines && resolveChartLineStroke(hiLowLines, theme);
  const bars = upDownBars === true ? {} : upDownBars;
  const width =
    options.slotWidth / (1 + (bars ? (bars.gapWidth ?? 150) : 150) / 100);
  const categories = new Map<number, (typeof options.anchors)[number][]>();
  for (const point of options.anchors) {
    const entries = categories.get(point.pointIndex);
    if (entries) entries.push(point);
    else categories.set(point.pointIndex, [point]);
  }
  const parts: string[] = [];
  for (const points of categories.values()) {
    const x = points[0]!.x;
    let top = points[0]!.y,
      bottom = top;
    for (const { y } of points) {
      top = Math.min(top, y);
      bottom = Math.max(bottom, y);
    }
    if (drop)
      parts.push(
        `<path d="M${x} ${Math.min(top, options.crossing)}V${Math.max(bottom, options.crossing)}" fill="none" ${strokeAttrs(drop)}/>`,
      );
    if (range && points.length > 1)
      parts.push(
        `<path d="M${x} ${top}V${bottom}" fill="none" ${strokeAttrs(range)}/>`,
      );
    if (!bars || options.seriesCount < 2) continue;
    const first = points.find((p) => p.groupSeriesIndex === 0),
      last = points.find((p) => p.groupSeriesIndex === options.seriesCount - 1);
    if (!first || !last) continue;
    // Both desktop engines draw a flat open/close bar with the down-bar border.
    const up =
      (last.plottedValue ?? last.value) > (first.plottedValue ?? first.value);
    const style = up ? bars.up : bars.down;
    const fill = options.paintFill(style?.fill ?? (up ? "lt1" : "dk1"));
    const border =
      style?.border === "none"
        ? undefined
        : resolveChartLineStroke(style?.border, theme);
    const stroke = border ? strokeAttrs(border) : 'stroke="none"';
    if (first.y === last.y) {
      if (border)
        parts.push(
          `<path d="M${x - width / 2} ${first.y}h${width}" fill="none" ${stroke}/>`,
        );
    } else
      parts.push(
        `<rect x="${x - width / 2}" y="${Math.min(first.y, last.y)}" width="${width}" height="${Math.abs(last.y - first.y)}" fill="${fill.paint}" fill-opacity="${fill.opacity}" ${stroke}/>`,
      );
  }
  return parts.join("");
}
