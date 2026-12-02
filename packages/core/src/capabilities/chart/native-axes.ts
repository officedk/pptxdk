import { isCircularGroup } from "#chart/circular-kind.ts";
import type { ThemeContext } from "#/kernel/capability.ts";

import { chartAxisPositionCodes } from "./chart-labels.ts";
import type {
  ParsedAxisCrossing,
  ParsedChart,
  ParsedChartAxis,
} from "./chart-model.ts";
import type { ChartAxis, ChartLine } from "./chart-types.ts";
import { excelDateSerial, defaultDateFormat } from "./date-axis.ts";
import { assertNever } from "./groups/emit-context.ts";
import { type ChartTextStyleXml } from "./native-labels.ts";
import { shapeProperties } from "./native-style.ts";
import { type ChartCells } from "./workbook.ts";
import { type XmlRaw, type XmlElement, el, raw } from "./xml-tree.ts";

function lineXml(
  value: boolean | ChartLine | undefined,
  theme: ThemeContext,
): XmlElement | undefined {
  if (value === undefined || value === true) return undefined;
  if (value === false)
    return el("c:spPr", null, el("a:ln", null, el("a:noFill")));
  return shapeProperties(value, theme);
}

function gridlines(
  value: ChartAxis | undefined,
  kind: "major" | "minor",
  theme: ThemeContext,
): XmlElement | undefined {
  const setting = kind === "major" ? value?.gridlines : value?.minorGridlines;
  if (setting === undefined || setting === false) return undefined;
  return el(
    kind === "major" ? "c:majorGridlines" : "c:minorGridlines",
    null,
    setting === true ? undefined : shapeProperties(setting, theme),
  );
}

function axisTitle(
  spec: ChartAxis,
  textStyles: ChartTextStyleXml,
  name: string,
): XmlRaw | undefined {
  return raw(textStyles.axisTitles?.get(name));
}

function axisScaling(spec: ChartAxis, valueAxis: boolean): XmlElement {
  const valueSpec = valueAxis
    ? (spec as Extract<ChartAxis, { kind: "value" }>)
    : undefined;
  return el(
    "c:scaling",
    null,
    valueSpec?.logBase === undefined
      ? undefined
      : el("c:logBase", { val: valueSpec.logBase }),
    el("c:orientation", { val: spec.reversed === true ? "maxMin" : "minMax" }),
    spec.kind === "date" && spec.max !== undefined
      ? el("c:max", { val: excelDateSerial(spec.max) })
      : valueSpec?.max === undefined
        ? undefined
        : el("c:max", { val: valueSpec.max }),
    spec.kind === "date" && spec.min !== undefined
      ? el("c:min", { val: excelDateSerial(spec.min) })
      : valueSpec?.min === undefined
        ? undefined
        : el("c:min", { val: valueSpec.min }),
  );
}

// Raw OOXML crossing owner: this field positions this axis inside its crossAx
// partner's domain. Author crossings are adapted to this partner owner in parse.
function axisCrossing(crossing: ParsedAxisCrossing): XmlElement {
  return crossing.kind === "crossesAt"
    ? el("c:crossesAt", { val: crossing.value })
    : el("c:crosses", { val: crossing.value });
}

function axisCrossBetween(
  parsed: ParsedChart,
  axis: ParsedChartAxis,
): "between" | "midCat" {
  if (axis.spec.kind === "value" && axis.spec.crossBetween !== undefined)
    return axis.spec.crossBetween === "midCategory" ? "midCat" : "between";
  let categoryUse = false;
  let areaOnly = true;
  for (const group of parsed.groups) {
    if (
      group.kind === "scatter" ||
      group.kind === "bubble" ||
      isCircularGroup(group)
    ) {
      continue;
    }
    if (group.axes.value !== axis) continue;
    categoryUse = true;
    if (group.kind !== "area") areaOnly = false;
  }
  // Scatter value axes keep the previous midCat candidate; category combinations use between
  // unless every category group sharing the axis is an area chart.
  if (!categoryUse) return "midCat";
  return areaOnly ? "midCat" : "between";
}

function axisXml(
  parsed: ParsedChart,
  axis: ParsedChartAxis,
  projectedScatterXAxes: ReadonlySet<number>,
  textStyles: ChartTextStyleXml,
  theme: ThemeContext,
): XmlElement {
  switch (axis.kind) {
    case "category": {
      const spec = axis.spec;
      return el(
        spec.kind === "date" ? "c:dateAx" : "c:catAx",
        null,
        el("c:axId", { val: axis.id }),
        axisScaling(spec, false),
        el("c:delete", { val: spec.visible === false }),
        el("c:axPos", { val: chartAxisPositionCodes[axis.position] }),
        gridlines(spec, "major", theme),
        gridlines(spec, "minor", theme),
        axisTitle(spec, textStyles, axis.name),
        el("c:numFmt", {
          formatCode:
            spec.kind === "date"
              ? (spec.numberFormat ?? defaultDateFormat)
              : "General",
          sourceLinked: spec.kind !== "date",
        }),
        el("c:majorTickMark", { val: spec.majorTickMark ?? "none" }),
        el("c:minorTickMark", { val: spec.minorTickMark ?? "none" }),
        el("c:tickLblPos", { val: spec.tickLabelPosition ?? "nextTo" }),
        lineXml(spec.line, theme),
        raw(textStyles.axisStyles?.get(axis.name)),
        el("c:crossAx", { val: axis.crossAxisId }),
        axisCrossing(axis.crossing),
        spec.kind === "date"
          ? [
              el("c:auto", { val: false }),
              el("c:baseTimeUnit", { val: spec.baseUnit ?? "days" }),
              spec.majorUnit === undefined
                ? undefined
                : el("c:majorUnit", { val: spec.majorUnit }),
              spec.majorTimeUnit === undefined
                ? undefined
                : el("c:majorTimeUnit", { val: spec.majorTimeUnit }),
              spec.minorUnit === undefined
                ? undefined
                : el("c:minorUnit", { val: spec.minorUnit }),
              spec.minorTimeUnit === undefined
                ? undefined
                : el("c:minorTimeUnit", { val: spec.minorTimeUnit }),
            ]
          : [
              el("c:auto", { val: true }),
              el("c:lblAlgn", { val: "ctr" }),
              el("c:lblOffset", { val: spec.labelOffset ?? 100 }),
              spec.tickLabelSkip === undefined
                ? undefined
                : el("c:tickLblSkip", { val: spec.tickLabelSkip }),
              spec.tickMarkSkip === undefined
                ? undefined
                : el("c:tickMarkSkip", { val: spec.tickMarkSkip }),
              el("c:noMultiLvlLbl", { val: false }),
            ],
      );
    }
    case "value": {
      const spec = axis.spec;
      const units = spec.displayUnits;
      // Source-formatted X cells also affect linked ticks, so keep an unspecified X axis at General.
      const isolateDefaultXFormat =
        spec.numberFormat === undefined && projectedScatterXAxes.has(axis.id);
      return el(
        "c:valAx",
        null,
        el("c:axId", { val: axis.id }),
        axisScaling(spec, true),
        el("c:delete", { val: spec.visible === false }),
        el("c:axPos", { val: chartAxisPositionCodes[axis.position] }),
        gridlines(spec, "major", theme),
        gridlines(spec, "minor", theme),
        axisTitle(spec, textStyles, axis.name),
        el("c:numFmt", {
          formatCode: isolateDefaultXFormat
            ? "General"
            : (spec.numberFormat ?? "General"),
          sourceLinked:
            spec.numberFormat === undefined && !isolateDefaultXFormat,
        }),
        el("c:majorTickMark", { val: spec.majorTickMark ?? "none" }),
        el("c:minorTickMark", { val: spec.minorTickMark ?? "none" }),
        el("c:tickLblPos", { val: spec.tickLabelPosition ?? "nextTo" }),
        lineXml(spec.line, theme),
        raw(textStyles.axisStyles?.get(axis.name)),
        el("c:crossAx", { val: axis.crossAxisId }),
        axisCrossing(axis.crossing),
        [
          el("c:crossBetween", { val: axisCrossBetween(parsed, axis) }),
          spec.majorUnit === undefined
            ? undefined
            : el("c:majorUnit", { val: spec.majorUnit }),
          spec.minorUnit === undefined
            ? undefined
            : el("c:minorUnit", { val: spec.minorUnit }),
          units === undefined
            ? undefined
            : el(
                "c:dispUnits",
                null,
                el("c:builtInUnit", {
                  val: typeof units === "string" ? units : units.unit,
                }),
                typeof units === "string" || units.title === undefined
                  ? undefined
                  : el(
                      "c:dispUnitsLbl",
                      null,
                      raw(textStyles.displayUnitLabels?.get(axis.name)),
                    ),
              ),
        ],
      );
    }
  }
  return assertNever(axis);
}

export function axes(
  parsed: ParsedChart,
  cells: ChartCells,
  textStyles: ChartTextStyleXml,
  theme: ThemeContext,
): XmlElement[] {
  return parsed.axes.map((axis) =>
    axisXml(parsed, axis, cells.projectedScatterXAxes, textStyles, theme),
  );
}
