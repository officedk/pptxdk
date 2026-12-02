import type { ThemeContext } from "#/kernel/capability.ts";

import {
  chartErrorBarValueTypes,
  chartTrendlineTypeValues,
} from "./chart-labels.ts";
import type { ChartErrorBars, ChartTrendline } from "./chart-types.ts";
import { numRef, numLit } from "./native-data.ts";
import { type PointLabelXml } from "./native-labels.ts";
import { chartLine } from "./native-style.ts";
import {
  type ErrorBarDirection,
  type ErrorBarChannel,
  type ErrorBarChannelMap,
  errorBarChannelKey,
  errorBarFormula,
} from "./workbook.ts";
import { type XmlElement, el, raw } from "./xml-tree.ts";

/**
 * Writes one native error-bar element.
 *
 * `channelDirection` selects the author-facing series axis used by the workbook map; category
 * custom bars always use `value` even when their native `errDir` is `y`. `nativeDirection` is
 * the serialized c:errDir: scatters emit their X/Y axis, line emits y, and bar/column/area rely
 * on the documented application default by omitting the element.
 */
export function errorBarXml(
  bars: ChartErrorBars,
  channelDirection: ErrorBarDirection,
  nativeDirection: "x" | "y" | undefined,
  seriesIndex: number,
  channels: ErrorBarChannelMap,
  theme: ThemeContext,
): XmlElement {
  const channel = (side: "plus" | "minus"): ErrorBarChannel => {
    const result = channels.get(
      errorBarChannelKey(seriesIndex, channelDirection, side),
    );
    if (result === undefined) {
      throw new Error("Missing workbook channel for a custom error bar");
    }
    return result;
  };
  let plus: XmlElement | undefined;
  let minus: XmlElement | undefined;
  if (bars.type === "custom") {
    if (bars.plus !== undefined) {
      const values = channel("plus");
      plus = el(
        "c:plus",
        null,
        values.values.length === 0
          ? numLit(values.values)
          : numRef(errorBarFormula(values), values.values),
      );
    }
    if (bars.minus !== undefined) {
      const values = channel("minus");
      minus = el(
        "c:minus",
        null,
        values.values.length === 0
          ? numLit(values.values)
          : numRef(errorBarFormula(values), values.values),
      );
    }
  }
  return el(
    "c:errBars",
    null,
    nativeDirection === undefined
      ? undefined
      : el("c:errDir", { val: nativeDirection }),
    el("c:errBarType", { val: bars.include ?? "both" }),
    el("c:errValType", { val: chartErrorBarValueTypes[bars.type] }),
    bars.endCap === false ? el("c:noEndCap", { val: true }) : undefined,
    plus,
    minus,
    bars.type === "custom" || bars.type === "standardError"
      ? undefined
      : el("c:val", { val: bars.value }),
    bars.line === undefined
      ? undefined
      : el("c:spPr", null, chartLine(bars.line, theme)),
  );
}

export function trendlineXml(
  value: ChartTrendline,
  theme: ThemeContext,
  label: PointLabelXml | undefined,
): XmlElement {
  const type = chartTrendlineTypeValues[value.type];
  return el(
    "c:trendline",
    null,
    value.name === undefined ? undefined : el("c:name", null, value.name),
    value.line === undefined
      ? undefined
      : el("c:spPr", null, chartLine(value.line, theme)),
    el("c:trendlineType", { val: type }),
    // CT_Trendline order: order, period, forecast, intercept, R-squared, equation.
    value.type === "polynomial"
      ? el("c:order", { val: value.order })
      : undefined,
    value.type === "movingAverage"
      ? el("c:period", { val: value.period })
      : undefined,
    value.forward === undefined
      ? undefined
      : el("c:forward", { val: value.forward }),
    value.backward === undefined
      ? undefined
      : el("c:backward", { val: value.backward }),
    value.type === "linear" ||
      value.type === "exponential" ||
      value.type === "polynomial"
      ? value.intercept === undefined
        ? undefined
        : el("c:intercept", { val: value.intercept })
      : undefined,
    value.type === "movingAverage"
      ? undefined
      : value.displayRSquared === undefined
        ? undefined
        : el("c:dispRSqr", { val: value.displayRSquared }),
    value.type === "movingAverage"
      ? undefined
      : value.displayEquation === undefined
        ? undefined
        : el("c:dispEq", { val: value.displayEquation }),
    value.label === undefined
      ? undefined
      : el(
          "c:trendlineLbl",
          null,
          raw(label?.customText),
          value.label.numberFormat === undefined
            ? undefined
            : el("c:numFmt", {
                formatCode: value.label.numberFormat,
                sourceLinked: false,
              }),
          raw(label?.properties),
        ),
  );
}
