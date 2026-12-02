import type { ThemeContext } from "#/kernel/capability.ts";
import { isCircularKind } from "#chart/circular-kind.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import { chartFillXml, solidChartColor, type ChartFill } from "./chart-fill.ts";
import type { ParsedChartGroup, ParsedChartSeries } from "./chart-model.ts";
import type { ChartKind, ChartLine, ChartPoint } from "./chart-types.ts";
import { excelDateSerial, defaultDateFormat } from "./date-axis.ts";
import { errorBarXml, trendlineXml } from "./native-analysis.ts";
import { strRef, numRef } from "./native-data.ts";
import {
  type ChartTextStyleXml,
  categoryRangeExtension,
  dataLabels,
  categoryLabelRange,
} from "./native-labels.ts";
import {
  chartLine,
  chartMarker,
  shapeProperties,
  frameShape,
} from "./native-style.ts";
import {
  sheet,
  columnName,
  type ChartSeriesCells,
  rangeFormula,
  type ErrorBarChannelMap,
} from "./workbook.ts";
import { type XmlElement, el, raw } from "./xml-tree.ts";

export function seriesShape(
  kind: ChartKind,
  itemColor: ChartFill | undefined,
  line: ChartLine | undefined,
  theme: ThemeContext,
): XmlElement | undefined {
  if (kind === "line") {
    const lineColor = solidChartColor(itemColor);
    const stroke =
      line === undefined
        ? lineColor === undefined
          ? undefined
          : { color: lineColor }
        : {
            ...line,
            ...(line.color === undefined && lineColor !== undefined
              ? { color: lineColor }
              : {}),
          };
    return stroke === undefined
      ? undefined
      : el("c:spPr", null, chartLine(stroke, theme));
  }
  if (itemColor === undefined && line === undefined) return undefined;
  return el(
    "c:spPr",
    null,
    itemColor === undefined ? undefined : raw(chartFillXml(itemColor, theme)),
    line === undefined ? undefined : chartLine(line, theme),
  );
}

export function categoryChartSeries(
  group: Extract<
    ParsedChartGroup,
    { kind: Exclude<ChartKind, "scatter" | "bubble"> }
  >,
  series: ParsedChartSeries,
  seriesCells: ChartSeriesCells,
  groupIndex: number,
  textStyles: ChartTextStyleXml,
  channels: ErrorBarChannelMap,
  theme: ThemeContext,
): XmlElement {
  const category = seriesCells.category;
  const value = seriesCells.value;
  const domain = "axes" in group ? group.axes.category.spec : undefined;
  const dateFormat =
    domain?.kind === "date"
      ? (domain.numberFormat ?? defaultDateFormat)
      : undefined;
  if (category === undefined || value === undefined) {
    throw new Error("Category chart series is missing workbook columns");
  }
  const categoryRange = categoryLabelRange(group, series, {
    categoryColumn: category.column,
    valueColumn: value.column,
    rows: series.categories.length,
  });
  const kind: ChartKind = group.kind;
  const bar = kind === "column" || kind === "bar";
  const lineChart = kind === "line";
  const pie = isCircularKind(kind);
  const markerSeries =
    lineChart ||
    group.kind === "stock" ||
    (group.kind === "radar" && !group.filled);
  const shapeKind = group.kind === "radar" && !group.filled ? "line" : kind;
  const itemShape =
    group.kind === "stock"
      ? shapeProperties("none", theme)
      : seriesShape(shapeKind, series.color, series.line, theme);
  const seriesExplosion =
    series.explosion ?? (isCircularGroup(group) ? group.explosion : undefined);
  const points = Object.entries<ChartPoint>(series.points ?? {}).flatMap(
    ([pointIndex, point]) => {
      const shape =
        (group.kind === "pieOfPie" || group.kind === "barOfPie") &&
        Number(pointIndex) === series.values.length
          ? frameShape(group.summarySlice, theme)
          : seriesShape(shapeKind, point.color, point.line, theme);
      const marker =
        markerSeries && point.marker !== undefined
          ? chartMarker(point.marker, theme, series.marker)
          : undefined;
      if (
        shape === undefined &&
        marker === undefined &&
        point.explosion === undefined &&
        point.invertIfNegative === undefined
      ) {
        return [];
      }
      return [
        el(
          "c:dPt",
          null,
          el("c:idx", { val: Number(pointIndex) }),
          bar && point.invertIfNegative !== undefined
            ? el("c:invertIfNegative", { val: point.invertIfNegative })
            : undefined,
          bar ? el("c:bubble3D", { val: false }) : undefined,
          marker,
          point.explosion === undefined
            ? undefined
            : el("c:explosion", { val: Math.round(point.explosion) }),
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
      strRef(`${sheet}!$${columnName(seriesCells.nameColumn)}$1`, [
        series.name,
      ]),
    ),
    itemShape,
    bar
      ? el("c:invertIfNegative", { val: series.invertIfNegative ?? false })
      : undefined,
    markerSeries && (group.kind !== "radar" || series.marker !== undefined)
      ? chartMarker(series.marker, theme)
      : undefined,
    pie && seriesExplosion !== undefined
      ? el("c:explosion", { val: Math.round(seriesExplosion) })
      : undefined,
    points,
    dataLabels(group, series, groupIndex, textStyles, theme, categoryRange),
    (series.trendlines ?? []).map((trendline, index) =>
      trendlineXml(
        trendline,
        theme,
        textStyles.trendlineLabels?.get(`${series.seriesIndex}:${index}`),
      ),
    ),
    series.errorBars === undefined
      ? undefined
      : errorBarXml(
          series.errorBars,
          "value",
          group.kind === "line" ? "y" : undefined,
          series.seriesIndex,
          channels,
          theme,
        ),
    // A true zero-observation series omits both optional data-source wrappers. An empty
    // wrapper is not equivalent, and the source must stay absent after native save.
    // Keep missing points and inherited labels intact even though WPS may label gaps as 0
    // or misrender empty rings beside filled ones.
    series.values.length === 0
      ? undefined
      : el(
          "c:cat",
          null,
          dateFormat !== undefined
            ? numRef(
                rangeFormula(category.column, category.pointCount),
                series.categories.map(excelDateSerial),
                { baseFormatCode: dateFormat, pointFormatCodes: [] },
              )
            : strRef(
                rangeFormula(category.column, category.pointCount),
                series.categories,
              ),
        ),
    series.values.length === 0
      ? undefined
      : el(
          "c:val",
          null,
          numRef(
            rangeFormula(value.column, category.pointCount),
            value.missingValue === undefined
              ? series.values
              : series.values.map((price) => price ?? value.missingValue!),
          ),
        ),
    lineChart ? el("c:smooth", { val: series.smooth ?? false }) : undefined,
    categoryRange === undefined
      ? undefined
      : categoryRangeExtension(categoryRange),
  );
}
