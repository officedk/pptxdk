import type { ThemeContext } from "#/kernel/capability.ts";

import {
  chartAccentSlot,
  chartFillXml,
  solidChartColor,
  type ChartFill,
} from "../../chart-fill.ts";
import type {
  ParsedBubbleGroup,
  ParsedBubbleSeries,
} from "../../chart-model.ts";
import type { ChartLine } from "../../chart-types.ts";
import { errorBarXml, trendlineXml } from "../../native-analysis.ts";
import { strRef, numRef } from "../../native-data.ts";
import { type ChartTextStyleXml, dataLabels } from "../../native-labels.ts";
import { seriesShape } from "../../native-series.ts";
import { chartLine } from "../../native-style.ts";
import {
  sheet,
  columnName,
  type ChartSeriesCells,
  rangeFormula,
  type ErrorBarChannelMap,
} from "../../workbook.ts";
import { type XmlElement, el, raw } from "../../xml-tree.ts";
import type { GroupEmitContext } from "../emit-context.ts";
import { needsWhiteBubbleBase } from "./fill.ts";

/** Both desktop editors show the white base. Screen preserves white in slide
 * shows while keeping the original fill available when the SDK rebuilds a point. */
function whiteBubbleShape(
  color: ChartFill,
  line: ChartLine,
  theme: ThemeContext,
) {
  return el(
    "c:spPr",
    null,
    raw(chartFillXml("#FFFFFF", theme)),
    chartLine(line, theme),
    el(
      "a:effectLst",
      null,
      el("a:fillOverlay", { blend: "screen" }, raw(chartFillXml(color, theme))),
    ),
  );
}

export function bubbleChartSeries(
  group: ParsedBubbleGroup,
  series: ParsedBubbleSeries,
  cells: ChartSeriesCells,
  groupIndex: number,
  varyPointColors: boolean,
  text: ChartTextStyleXml,
  channels: ErrorBarChannelMap,
  theme: ThemeContext,
): XmlElement {
  if (
    cells.x === undefined ||
    cells.y === undefined ||
    cells.size === undefined
  )
    throw new Error("Bubble series is missing workbook columns");
  const showNegatives = group.showNegativeBubbles === true;
  const points = series.size.flatMap((size, index) => {
    const point = series.points?.[index];
    const accent = chartAccentSlot(
      varyPointColors ? index : series.seriesIndex,
    );
    const color = point?.color ?? series.color ?? accent;
    const line = point?.line ?? series.line;
    const x = series.x[index];
    const y = series.y[index];
    const whiteBase =
      showNegatives &&
      size !== null &&
      size < 0 &&
      group.bubbleScale !== 0 &&
      x != null &&
      y != null &&
      (group.axes.x.spec.logBase === undefined || x > 0) &&
      (group.axes.y.spec.logBase === undefined || y > 0) &&
      needsWhiteBubbleBase(color, theme);
    const styled = point?.color !== undefined || point?.line !== undefined;
    if (!whiteBase && !styled && point?.invertIfNegative === undefined)
      return [];
    // A point shape replaces the complete series shape in desktop editors.
    const shape = whiteBase
      ? whiteBubbleShape(
          color,
          line ?? { color: solidChartColor(color) ?? accent },
          theme,
        )
      : styled
        ? seriesShape(
            "bubble",
            showNegatives ? color : point?.color,
            showNegatives ? line : point?.line,
            theme,
          )
        : undefined;
    return [
      el(
        "c:dPt",
        null,
        el("c:idx", { val: index }),
        point?.invertIfNegative === undefined
          ? undefined
          : el("c:invertIfNegative", { val: point.invertIfNegative }),
        shape,
      ),
    ];
  });
  return el(
    "c:ser",
    null,
    el("c:idx", { val: series.seriesIndex }),
    el("c:order", { val: series.seriesIndex }),
    el(
      "c:tx",
      null,
      strRef(`${sheet}!$${columnName(cells.nameColumn)}$1`, [series.name]),
    ),
    seriesShape("bubble", series.color, series.line, theme),
    series.invertIfNegative === undefined
      ? undefined
      : el("c:invertIfNegative", { val: series.invertIfNegative }),
    points,
    dataLabels(group, series, groupIndex, text, theme),
    (series.trendlines ?? []).map((trendline, index) =>
      trendlineXml(
        trendline,
        theme,
        text.trendlineLabels?.get(`${series.seriesIndex}:${index}`),
      ),
    ),
    (["x", "y"] as const).flatMap((direction) => {
      const bars = series.errorBars?.[direction];
      return bars === undefined
        ? []
        : [
            errorBarXml(
              bars,
              direction,
              direction,
              series.seriesIndex,
              channels,
              theme,
            ),
          ];
    }),
    series.x.length === 0
      ? undefined
      : [
          el(
            "c:xVal",
            null,
            numRef(
              rangeFormula(cells.x.column, series.x.length),
              series.x,
              cells.x.labelFormats,
            ),
          ),
          el(
            "c:yVal",
            null,
            numRef(rangeFormula(cells.y.column, series.y.length), series.y),
          ),
          el(
            "c:bubbleSize",
            null,
            numRef(
              rangeFormula(
                cells.size.plottedColumn ?? cells.size.column,
                series.size.length,
              ),
              cells.size.plottedColumn === undefined
                ? series.size
                : series.size.map((size, index) =>
                    series.x[index] == null ||
                    series.y[index] == null ||
                    size === null
                      ? "#N/A"
                      : size,
                  ),
            ),
          ),
        ],
  );
}

export function emitBubble(
  group: ParsedBubbleGroup,
  { items, groupLabels }: GroupEmitContext,
): XmlElement {
  return el(
    "c:bubbleChart",
    null,
    group.varyColors === undefined
      ? undefined
      : el("c:varyColors", { val: group.varyColors }),
    items,
    groupLabels,
    group.bubbleScale === undefined
      ? undefined
      : el("c:bubbleScale", { val: group.bubbleScale }),
    group.showNegativeBubbles === undefined
      ? undefined
      : el("c:showNegBubbles", { val: group.showNegativeBubbles }),
    group.sizeRepresents === undefined
      ? undefined
      : el("c:sizeRepresents", {
          val: group.sizeRepresents === "width" ? "w" : "area",
        }),
    el("c:axId", { val: group.axes.x.id }),
    el("c:axId", { val: group.axes.y.id }),
  );
}
