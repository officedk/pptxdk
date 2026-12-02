import type { TextStyle } from "#/capabilities/shared/text-service.ts";
import type { Rect, ThemeContext } from "#/kernel/capability.ts";
import { solidChartColor } from "#chart/chart-fill.ts";
import {
  variesAxisChartPoints,
  type ParsedChart,
  type ParsedChartGroup,
} from "#chart/chart-model.ts";

import { resolvePointSegmentStroke } from "./line-path.ts";
import { renderMarkerSvg, resolveEffectiveMarker } from "./markers.ts";
import {
  chartAccentSlot,
  type ChartFillPainter,
  resolveChartLineStroke,
  resolveSeriesColor,
} from "./style.ts";
import {
  measureChartText,
  renderChartTextSvg,
  type ChartTextClipAllocator,
} from "./text-render.ts";
import { type ChartLegendEntry, type ChartLegendMarker } from "./types.ts";

export type LegendPosition = "top" | "bottom" | "left" | "right" | "topRight";

function toLegendMarker(
  resolved: ReturnType<typeof resolveEffectiveMarker>,
): ChartLegendMarker | undefined {
  if (resolved === undefined) return undefined;
  return {
    symbol: resolved.symbol,
    fill: resolved.fill,
    ...(resolved.stroke === undefined
      ? {}
      : {
          strokeHex: resolved.stroke.hex,
          strokeAlpha: resolved.stroke.alpha,
          strokeWidth: resolved.stroke.width,
        }),
  };
}

export function collectSeriesKeys(
  parsed: ParsedChart,
  theme: ThemeContext,
): ChartLegendEntry[] {
  const entries: ChartLegendEntry[] = [];
  for (const group of parsed.groups) {
    switch (group.kind) {
      case "bubble":
      case "column":
      case "bar":
      case "area": {
        for (const series of group.series) {
          const color = resolveSeriesColor(
            solidChartColor(series.color),
            series.seriesIndex,
            theme,
          );
          const stroke =
            series.line === undefined
              ? undefined
              : resolveChartLineStroke(series.line, theme, {
                  color: "dk1",
                  width: 1,
                });
          entries.push({
            label: series.name,
            ...(series.color === undefined ? {} : { fill: series.color }),
            colorHex: color.hex,
            colorAlpha: color.alpha ?? 1,
            kind: group.kind === "bubble" ? "bubble" : "swatch",
            ...(stroke === undefined
              ? {}
              : {
                  strokeHex: stroke.hex,
                  strokeAlpha: stroke.alpha,
                  strokeWidth: stroke.width,
                  ...(stroke.dashArray === undefined
                    ? {}
                    : { dashArray: stroke.dashArray }),
                }),
          });
        }
        break;
      }
      case "pie":
      case "pieOfPie":
      case "barOfPie":
      case "doughnut": {
        // Pie and doughnut legends explain category slices; independent-category doughnuts
        // strictly use the first declared ring's categories.
        const firstSeries = group.series[0];
        if (firstSeries === undefined) break;
        for (let j = 0; j < firstSeries.categories.length; j += 1) {
          const point = firstSeries.points?.[j];
          const color = resolveSeriesColor(
            solidChartColor(point?.color ?? firstSeries.color),
            group.varyColors === false ? firstSeries.seriesIndex : j,
            theme,
          );
          const lineSpec = point?.line ?? firstSeries.line;
          const stroke =
            lineSpec === undefined
              ? undefined
              : resolveChartLineStroke(lineSpec, theme, {
                  color: "dk1",
                  width: 1,
                });
          entries.push({
            label: firstSeries.categories[j] ?? "",
            fill:
              point?.color ??
              firstSeries.color ??
              chartAccentSlot(
                group.varyColors === false ? firstSeries.seriesIndex : j,
              ),
            colorHex: color.hex,
            colorAlpha: color.alpha ?? 1,
            kind: "swatch",
            ...(stroke === undefined
              ? {}
              : {
                  strokeHex: stroke.hex,
                  strokeAlpha: stroke.alpha,
                  strokeWidth: stroke.width,
                  ...(stroke.dashArray === undefined
                    ? {}
                    : { dashArray: stroke.dashArray }),
                }),
          });
        }
        break;
      }
      case "stock":
      case "radar":
      case "line": {
        for (const series of group.series) {
          const fallbackColor =
            series.line?.color ??
            solidChartColor(series.color) ??
            chartAccentSlot(series.seriesIndex);
          const stroke = resolveChartLineStroke(series.line, theme, {
            color: fallbackColor,
            width: 2,
          })!;
          const marker = toLegendMarker(
            resolveEffectiveMarker({
              groupDefaultEnabled: group.kind === "radar" && group.markers,
              seriesMarker: series.marker,
              pointMarker: undefined,
              seriesColor: solidChartColor(series.color),
              pointColor: undefined,
              seriesIndex: series.seriesIndex,
              theme,
            }),
          );
          entries.push({
            label: series.name,
            colorHex: stroke.hex,
            colorAlpha: stroke.alpha,
            kind:
              group.kind === "stock"
                ? "marker"
                : group.kind === "radar" && group.filled
                  ? "swatch"
                  : "line",
            ...(group.kind === "radar" &&
            group.filled &&
            series.color !== undefined
              ? { fill: series.color }
              : {}),
            strokeWidth: stroke.width,
            ...(stroke.dashArray === undefined
              ? {}
              : { dashArray: stroke.dashArray }),
            ...(marker === undefined ? {} : { marker }),
          });
        }
        break;
      }
      case "scatter": {
        const hasLine = group.line !== false;
        for (const series of group.series) {
          const fallbackColor =
            series.line?.color ??
            series.color ??
            chartAccentSlot(series.seriesIndex);
          const stroke = hasLine
            ? resolveChartLineStroke(series.line, theme, {
                color: fallbackColor,
                width: 2,
              })!
            : undefined;
          const color = resolveSeriesColor(
            series.color,
            series.seriesIndex,
            theme,
          );
          const marker = toLegendMarker(
            group.markers
              ? resolveEffectiveMarker({
                  groupDefaultEnabled: true,
                  seriesMarker: series.marker,
                  pointMarker: undefined,
                  seriesColor: series.color,
                  pointColor: undefined,
                  seriesIndex: series.seriesIndex,
                  theme,
                })
              : undefined,
          );
          entries.push({
            label: series.name,
            colorHex: stroke?.hex ?? color.hex,
            colorAlpha: stroke?.alpha ?? color.alpha ?? 1,
            kind: hasLine ? "line" : "marker",
            ...(stroke === undefined
              ? {}
              : {
                  strokeWidth: stroke.width,
                  ...(stroke.dashArray === undefined
                    ? {}
                    : { dashArray: stroke.dashArray }),
                }),
            ...(marker === undefined ? {} : { marker }),
          });
        }
        break;
      }
    }
  }
  return entries;
}

/** Native legends identify points for a single varying series. Data table keys still identify rows. */
function varyingPointKeys(
  group: ParsedChartGroup,
  theme: ThemeContext,
): ChartLegendEntry[] {
  const series = group.series[0];
  if (!series) return [];
  const labels =
    "categories" in series
      ? series.categories
      : series.x.map((x) => String(x ?? ""));
  return labels.map((label, index) => {
    const point = series.points?.[index];
    const fill = point?.color ?? series.color ?? chartAccentSlot(index);
    const solid = solidChartColor(fill);
    const color = resolveSeriesColor(solid, index, theme);
    const isStroke =
      group.kind === "radar" ||
      group.kind === "line" ||
      group.kind === "scatter";
    const line = point?.line ?? series.line;
    const stroke = isStroke
      ? resolvePointSegmentStroke({
          pointLine: point?.line,
          pointColor: solidChartColor(point?.color),
          varyingPointIndex: index,
          seriesLine: series.line,
          seriesColor: solidChartColor(series.color),
          seriesIndex: series.seriesIndex,
          baseStroke: resolveChartLineStroke(series.line, theme, {
            color:
              solidChartColor(series.color) ??
              chartAccentSlot(series.seriesIndex),
            width: 2,
          })!,
          theme,
        })
      : line === undefined
        ? undefined
        : resolveChartLineStroke(line, theme, {
            color: solid ?? chartAccentSlot(index),
            width: 1,
          });
    const marker = isStroke
      ? toLegendMarker(
          resolveEffectiveMarker({
            groupDefaultEnabled:
              (group.kind === "radar" || group.kind === "scatter") &&
              group.markers,
            seriesMarker:
              series.marker ??
              (group.kind === "radar" && group.markers
                ? { symbol: "auto" }
                : undefined),
            pointMarker: point?.marker,
            seriesColor: solidChartColor(series.color),
            pointColor: solidChartColor(point?.color),
            seriesIndex: index,
            theme,
          }),
        )
      : undefined;
    return {
      label,
      fill,
      kind:
        group.kind === "bubble"
          ? "bubble"
          : group.kind === "scatter" && !group.line
            ? "marker"
            : isStroke
              ? "line"
              : "swatch",
      colorHex: isStroke && stroke ? stroke.hex : color.hex,
      colorAlpha: isStroke && stroke ? stroke.alpha : (color.alpha ?? 1),
      ...(stroke
        ? {
            strokeHex: stroke.hex,
            strokeWidth: stroke.width,
            strokeAlpha: stroke.alpha,
            ...(stroke.dashArray === undefined
              ? {}
              : { dashArray: stroke.dashArray }),
          }
        : {}),
      ...(marker ? { marker } : {}),
    };
  });
}

export function collectLegendEntries(
  parsed: ParsedChart,
  theme: ThemeContext,
): (ChartLegendEntry & { readonly index: number })[] {
  const group = parsed.groups.find((group) =>
    variesAxisChartPoints(group, parsed.series.length),
  );
  const entries = group
    ? varyingPointKeys(group, theme)
    : collectSeriesKeys(parsed, theme);
  for (const series of parsed.series) {
    for (const trendline of series.trendlines ?? []) {
      const nativeNames = {
        linear: "Linear",
        polynomial: "Poly.",
        logarithmic: "Log.",
        exponential: "Expon.",
        power: "Power",
        movingAverage: `${trendline.period ?? ""} per. Mov. Avg.`,
      };
      const stroke = resolveChartLineStroke(trendline.line, theme, {
        color:
          solidChartColor(series.color) ?? chartAccentSlot(series.seriesIndex),
        width: 1.5,
      });
      if (stroke === undefined) continue;
      entries.push({
        label:
          trendline.name ?? `${nativeNames[trendline.type]} (${series.name})`,
        kind: "line",
        colorHex: stroke.hex,
        colorAlpha: stroke.alpha,
        strokeWidth: stroke.width,
        ...(stroke.dashArray === undefined
          ? {}
          : { dashArray: stroke.dashArray }),
      });
    }
  }
  return entries.flatMap((entry, index) => {
    const config = parsed.legend?.entries?.[index];
    if (config?.hidden === true) return [];
    return [
      {
        ...entry,
        index,
        ...(config?.style === undefined ? {} : { style: config.style }),
      },
    ];
  });
}

type MeasuredLegendItem = {
  readonly entry: ChartLegendEntry;
  readonly itemWidth: number;
  readonly textHeight: number;
};

export type MeasuredLegend = {
  readonly width: number;
  readonly height: number;
  readonly swatchSize: number;
  readonly iconWidth: number;
  readonly swatchGap: number;
  readonly itemGapX: number;
  readonly rowGapY: number;
  readonly rowHeight: number;
  readonly rows: readonly (readonly MeasuredLegendItem[])[];
};

export function measureLegend(options: {
  readonly entries: readonly ChartLegendEntry[];
  readonly position: LegendPosition;
  readonly maxWidth: number;
  readonly fontSizePx: number;
  readonly style: TextStyle | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
}): MeasuredLegend {
  const { entries, position, maxWidth, fontSizePx, style, theme, slideNumber } =
    options;
  const swatchSize = Math.max(5, Math.min(fontSizePx * 0.72, 12));
  const hasLineEntry = entries.some((entry) => entry.kind === "line");
  const iconWidth = hasLineEntry
    ? Math.max(swatchSize, Math.min(fontSizePx * 1.3, 18))
    : swatchSize;
  const swatchGap = Math.max(3, swatchSize * 0.45);
  const itemGapX = Math.max(8, fontSizePx * 0.75);
  const rowGapY = Math.max(2, fontSizePx * 0.25);

  const items: MeasuredLegendItem[] = entries.map((entry) => {
    const measured = measureChartText({
      text: entry.label,
      style: { ...style, ...entry.style },
      theme,
      slideNumber,
      labelPath: "Chart.legend",
    });
    return {
      entry,
      itemWidth: iconWidth + swatchGap + measured.width,
      textHeight: Math.max(swatchSize, measured.height),
    };
  });

  const rowHeight = Math.max(
    swatchSize,
    ...items.map((item) => item.textHeight),
  );

  if (position === "top" || position === "bottom") {
    const rows: MeasuredLegendItem[][] = [];
    let currentRow: MeasuredLegendItem[] = [];
    let currentWidth = 0;
    const limit = Math.max(20, maxWidth);
    for (const item of items) {
      const nextWidth =
        currentRow.length === 0
          ? item.itemWidth
          : currentWidth + itemGapX + item.itemWidth;
      if (currentRow.length > 0 && nextWidth > limit) {
        rows.push(currentRow);
        currentRow = [item];
        currentWidth = item.itemWidth;
      } else {
        currentRow.push(item);
        currentWidth = nextWidth;
      }
    }
    if (currentRow.length > 0) rows.push(currentRow);
    const maxRowWidth = Math.max(
      0,
      ...rows.map((row) =>
        row.reduce(
          (sum, item, idx) => sum + item.itemWidth + (idx > 0 ? itemGapX : 0),
          0,
        ),
      ),
    );
    const totalHeight =
      rows.length === 0
        ? 0
        : rows.length * rowHeight + (rows.length - 1) * rowGapY;
    return {
      width: Math.min(maxWidth, maxRowWidth),
      height: totalHeight,
      swatchSize,
      iconWidth,
      swatchGap,
      itemGapX,
      rowGapY,
      rowHeight,
      rows,
    };
  }

  const rows = items.map((item) => [item]);
  const widest = Math.max(0, ...items.map((item) => item.itemWidth));
  const totalHeight =
    rows.length === 0
      ? 0
      : rows.length * rowHeight + (rows.length - 1) * rowGapY;
  return {
    width: widest,
    height: totalHeight,
    swatchSize,
    iconWidth,
    swatchGap,
    itemGapX,
    rowGapY,
    rowHeight,
    rows,
  };
}

export function renderLegendIconSvg(
  entry: ChartLegendEntry,
  x: number,
  rowY: number,
  measured: Pick<MeasuredLegend, "rowHeight" | "swatchSize" | "iconWidth">,
  paintFill: ChartFillPainter,
): string {
  const cy = rowY + measured.rowHeight / 2;
  const cx = x + measured.iconWidth / 2;

  if (entry.kind === "swatch" || entry.kind === "bubble") {
    const size = measured.swatchSize;
    const swatchX = cx - size / 2;
    const swatchY = cy - size / 2;
    const dashAttr =
      entry.dashArray === undefined
        ? ""
        : ` stroke-dasharray="${entry.dashArray}"`;
    const strokeAttr =
      entry.strokeWidth === undefined
        ? ""
        : ` stroke="#${entry.strokeHex ?? entry.colorHex}" stroke-opacity="${entry.strokeAlpha ?? 1}" stroke-width="${Math.min(1.5, entry.strokeWidth)}"${dashAttr}`;
    const fill =
      entry.fill === undefined
        ? { paint: `#${entry.colorHex}`, opacity: entry.colorAlpha }
        : paintFill(entry.fill);
    if (entry.kind === "bubble")
      return `<circle cx="${cx}" cy="${cy}" r="${size / 2}" fill="${fill.paint}" fill-opacity="${fill.opacity}"${strokeAttr}/>`;
    return `<rect x="${swatchX}" y="${swatchY}" width="${size}" height="${size}" fill="${fill.paint}" fill-opacity="${fill.opacity}"${strokeAttr}/>`;
  }

  const parts: string[] = [];
  if (entry.kind === "line") {
    const strokeW = Math.min(2.5, Math.max(1.25, entry.strokeWidth ?? 2));
    const dashAttr =
      entry.dashArray === undefined
        ? ""
        : ` stroke-dasharray="${entry.dashArray}"`;
    parts.push(
      `<line x1="${x}" y1="${cy}" x2="${x + measured.iconWidth}" y2="${cy}" stroke="#${entry.colorHex}" stroke-opacity="${entry.colorAlpha}" stroke-width="${strokeW}"${dashAttr} stroke-linecap="round"/>`,
    );
  }

  if (entry.marker !== undefined) {
    const r = Math.min(measured.swatchSize * 0.42, 4);
    parts.push(
      renderMarkerSvg(
        cx,
        cy,
        {
          symbol: entry.marker.symbol,
          radius: r,
          fill: entry.marker.fill,
          ...(entry.marker.strokeHex === undefined
            ? {}
            : {
                stroke: {
                  hex: entry.marker.strokeHex,
                  alpha: entry.marker.strokeAlpha ?? 1,
                  width: Math.min(1.5, entry.marker.strokeWidth ?? 1),
                },
              }),
        },
        paintFill,
      ),
    );
  }

  return parts.join("");
}

export function renderLegendSvg(options: {
  readonly paintFill: ChartFillPainter;
  readonly measured: MeasuredLegend;
  readonly position: LegendPosition;
  readonly legendBox: Rect;
  readonly style: TextStyle | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
  readonly clipAllocator: ChartTextClipAllocator;
}): string {
  const {
    measured,
    position,
    legendBox,
    style,
    theme,
    slideNumber,
    clipAllocator,
  } = options;
  if (
    measured.rows.length === 0 ||
    legendBox.width <= 0 ||
    legendBox.height <= 0
  ) {
    return "";
  }

  const parts: string[] = [];
  const totalContentHeight =
    measured.rows.length * measured.rowHeight +
    Math.max(0, measured.rows.length - 1) * measured.rowGapY;
  const startY =
    position === "topRight"
      ? legendBox.y
      : legendBox.y + Math.max(0, (legendBox.height - totalContentHeight) / 2);

  for (let r = 0; r < measured.rows.length; r += 1) {
    const row = measured.rows[r]!;
    const rowY = startY + r * (measured.rowHeight + measured.rowGapY);
    if (rowY >= legendBox.y + legendBox.height) break;

    const rowWidth = row.reduce(
      (sum, item, idx) =>
        sum + item.itemWidth + (idx > 0 ? measured.itemGapX : 0),
      0,
    );
    let cursorX =
      position === "top" || position === "bottom"
        ? legendBox.x + Math.max(0, (legendBox.width - rowWidth) / 2)
        : legendBox.x;

    for (const item of row) {
      parts.push(
        renderLegendIconSvg(
          item.entry,
          cursorX,
          rowY,
          measured,
          options.paintFill,
        ),
      );
      const textX = cursorX + measured.iconWidth + measured.swatchGap;
      const availableTextWidth = Math.max(
        1,
        Math.min(
          item.itemWidth - measured.iconWidth - measured.swatchGap,
          legendBox.x + legendBox.width - textX,
        ),
      );
      parts.push(
        renderChartTextSvg({
          text: item.entry.label,
          box: {
            x: textX,
            y: rowY,
            width: availableTextWidth,
            height: measured.rowHeight,
          },
          style: { ...style, ...item.entry.style },
          theme,
          slideNumber,
          labelPath: "Chart.legend",
          align: "left",
          verticalAlign: "middle",
          wrap: false,
          clipBox: legendBox,
          clipAllocator,
        }),
      );
      cursorX += item.itemWidth + measured.itemGapX;
    }
  }

  return parts.join("");
}
