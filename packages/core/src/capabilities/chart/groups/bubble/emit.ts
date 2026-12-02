import { isTextGradient, type ThemeContext } from "#/kernel/capability.ts";

import { chartFillXml, type ChartFill } from "../../chart-fill.ts";
import type {
  ParsedBubbleGroup,
  ParsedBubbleSeries,
} from "../../chart-model.ts";
import type { ChartLine } from "../../chart-types.ts";
import { errorBarXml, trendlineXml } from "../../native-analysis.ts";
import { strRef, numRef } from "../../native-data.ts";
import { type ChartTextStyleXml, dataLabels } from "../../native-labels.ts";
import { seriesShape } from "../../native-series.ts";
import {
  sheet,
  columnName,
  type ChartSeriesCells,
  rangeFormula,
  type ErrorBarChannelMap,
} from "../../workbook.ts";
import { type XmlElement, el, raw } from "../../xml-tree.ts";
import type { GroupEmitContext } from "../emit-context.ts";

/** Native bubble inversion turns a black base white. Screening an opaque gradient
 * against those two bases preserves the positive gradient and the negative white. */
function bubbleShape(
  color: ChartFill | undefined,
  line: ChartLine | undefined,
  showNegatives: boolean | undefined,
  theme: ThemeContext,
) {
  if (
    !showNegatives ||
    color === undefined ||
    !isTextGradient(color) ||
    !color.stops.every(
      (stop) => (theme.resolveColor(stop.color).alpha ?? 1) === 1,
    )
  )
    return seriesShape("bubble", color, line, theme);
  const base = seriesShape("bubble", "#000000", line, theme)!;
  return el(
    "c:spPr",
    null,
    base.children,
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
  const points = Object.entries(series.points ?? {}).flatMap(
    ([index, point]) => {
      const shape = bubbleShape(
        point.color,
        point.line,
        group.showNegativeBubbles,
        theme,
      );
      if (shape === undefined && point.invertIfNegative === undefined)
        return [];
      return [
        el(
          "c:dPt",
          null,
          el("c:idx", { val: Number(index) }),
          point.invertIfNegative === undefined
            ? undefined
            : el("c:invertIfNegative", { val: point.invertIfNegative }),
          shape,
        ),
      ];
    },
  );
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
    bubbleShape(series.color, series.line, group.showNegativeBubbles, theme),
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
              rangeFormula(cells.size.column, series.size.length),
              series.size,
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
