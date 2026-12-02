import type { ThemeContext } from "#/kernel/capability.ts";

import {
  chartAccentSlot,
  chartFillXml,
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
import { bubbleFillMode, type BubbleFillMode } from "./fill.ts";

/** Screen preserves an opaque gradient over the positive black base and the
 * native negative white base. Transparent paint needs a separate white overlay
 * on each currently visible negative observation to keep positives transparent. */
function bubbleShape(
  color: ChartFill | undefined,
  line: ChartLine | undefined,
  mode: BubbleFillMode,
  theme: ThemeContext,
  mask = false,
  pointOverride = false,
) {
  if (!mask && mode !== "opaque-gradient" && !pointOverride)
    return seriesShape("bubble", color, line, theme);
  const base = mode === "opaque-gradient" ? "#000000" : color;
  const overlay = mask
    ? "#FFFFFF"
    : mode === "opaque-gradient"
      ? color
      : undefined;
  // A literal noFill gives PowerPoint no surface to overlay. A transparent
  // placeholder contributes no author color and still provides that surface.
  const fill =
    mask && base === "none"
      ? el(
          "a:solidFill",
          null,
          el("a:schemeClr", { val: "phClr" }, el("a:alpha", { val: 0 })),
        )
      : base === undefined
        ? undefined
        : raw(chartFillXml(base, theme));
  return el(
    "c:spPr",
    null,
    fill,
    chartLine(line, theme),
    el(
      "a:effectLst",
      null,
      overlay === undefined
        ? undefined
        : el(
            "a:fillOverlay",
            { blend: "screen" },
            raw(chartFillXml(overlay, theme)),
          ),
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
  const showNegatives = group.showNegativeBubbles === true;
  const seriesMode = showNegatives
    ? bubbleFillMode(series.color, theme)
    : "native";
  const points = series.size.flatMap((size, index) => {
    const point = series.points?.[index];
    const mode =
      showNegatives && point?.color !== undefined
        ? bubbleFillMode(point.color, theme)
        : seriesMode;
    const x = series.x[index];
    const y = series.y[index];
    const mask =
      mode === "transparent" &&
      size !== null &&
      size < 0 &&
      group.bubbleScale !== 0 &&
      x != null &&
      y != null &&
      (group.axes.x.spec.logBase === undefined || x > 0) &&
      (group.axes.y.spec.logBase === undefined || y > 0);
    const styled = point?.color !== undefined || point?.line !== undefined;
    if (!mask && !styled && point?.invertIfNegative === undefined) return [];
    // A point spPr replaces both fill and stroke in the desktop chart engines.
    // An inherited fill can stay absent underneath a fully opaque white mask.
    const shape =
      !mask && !styled
        ? undefined
        : bubbleShape(
            showNegatives && !mask
              ? (point?.color ??
                  series.color ??
                  chartAccentSlot(
                    group.varyColors ? index : series.seriesIndex,
                  ))
              : point?.color,
            showNegatives ? (point?.line ?? series.line) : point?.line,
            mode,
            theme,
            mask,
            showNegatives,
          );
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
    bubbleShape(series.color, series.line, seriesMode, theme),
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
