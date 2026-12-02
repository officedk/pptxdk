import type { ThemeContext } from "#/kernel/capability.ts";
import type { ParsedChartGroup, ParsedScatterSeries } from "#chart/chart-model.ts";
import type { ChartPoint } from "#chart/chart-types.ts";
import type { ParsedScatterGroup } from "#chart/chart-model.ts";
import { strRef, numRef } from "../../native-data.ts";
import { chartMarker } from "../../native-style.ts";
import { errorBarXml, trendlineXml } from "../../native-analysis.ts";
import { type GroupEmitContext } from "../emit-context.ts";
import { type XmlElement, el } from "../../xml-tree.ts";
import { seriesShape } from "../../native-series.ts";
import { sheet, columnName, type ChartSeriesCells, rangeFormula, type ErrorBarChannelMap } from "../../workbook.ts";
import { type ChartTextStyleXml, dataLabels } from "../../native-labels.ts";

function scatterMarkerXml(
  group: Extract<ParsedChartGroup, { kind: "scatter" }>,
  series: ParsedScatterSeries,
  theme: ThemeContext,
): XmlElement {
  if (!group.markers || series.marker === false) {
    return el("c:marker", null, el("c:symbol", { val: "none" }));
  }
  if (series.marker === undefined || series.marker === true) {
    return chartMarker(
      {
        symbol: "circle",
        ...(series.color === undefined ? {} : { fill: series.color }),
      },
      theme,
    );
  }
  return chartMarker(
    {
      ...series.marker,
      ...(series.marker.fill === undefined && series.color !== undefined
        ? { fill: series.color }
        : {}),
    },
    theme,
  );
}

export function scatterChartSeries(
  group: Extract<ParsedChartGroup, { kind: "scatter" }>,
  series: ParsedScatterSeries,
  seriesCells: ChartSeriesCells,
  groupIndex: number,
  textStyles: ChartTextStyleXml,
  channels: ErrorBarChannelMap,
  theme: ThemeContext,
): XmlElement {
  if (seriesCells.x === undefined || seriesCells.y === undefined) {
    throw new Error("Scatter chart series is missing workbook columns");
  }
  // MS-OE376 2.1.1642d: Office loads scatterStyle "marker" as "lineMarker" and
  // keeps a connecting line unless the series disables it. Markers-only intent
  // therefore needs an explicit series noFill rather than the group enum alone.
  const itemShape =
    group.line === undefined || group.line === false
      ? el("c:spPr", null, el("a:ln", null, el("a:noFill")))
      : seriesShape("line", series.color, series.line, theme);
  const points = Object.entries<ChartPoint>(series.points ?? {}).flatMap(
    ([pointIndex, point]) => {
      const shape = seriesShape("scatter", point.color, point.line, theme);
      const marker =
        point.marker === undefined
          ? undefined
          : chartMarker(point.marker, theme);
      if (shape === undefined && marker === undefined) return [];
      return [
        el(
          "c:dPt",
          null,
          el("c:idx", { val: Number(pointIndex) }),
          marker,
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
    scatterMarkerXml(group, series, theme),
    points,
    dataLabels(group, series, groupIndex, textStyles, theme),
    (series.trendlines ?? []).map((trendline, index) =>
      trendlineXml(
        trendline,
        theme,
        textStyles.trendlineLabels?.get(`${series.seriesIndex}:${index}`),
      ),
    ),
    series.errorBars?.x === undefined
      ? undefined
      : errorBarXml(
          series.errorBars.x,
          "x",
          "x",
          series.seriesIndex,
          channels,
          theme,
        ),
    series.errorBars?.y === undefined
      ? undefined
      : errorBarXml(
          series.errorBars.y,
          "y",
          "y",
          series.seriesIndex,
          channels,
          theme,
        ),
    // Scatter X/Y are one paired data source; omit both wrappers for zero observations.
    series.x.length === 0
      ? undefined
      : el(
          "c:xVal",
          null,
          numRef(
            rangeFormula(seriesCells.x.column, seriesCells.x.pointCount),
            series.x,
            seriesCells.x.labelFormats,
          ),
        ),
    series.x.length === 0
      ? undefined
      : el(
          "c:yVal",
          null,
          numRef(
            rangeFormula(seriesCells.y.column, seriesCells.y.pointCount),
            series.y,
          ),
        ),
    group.line === "smooth" || group.line === "straight"
      ? el("c:smooth", { val: group.line === "smooth" })
      : undefined,
  );
}

function scatterStyle(
  group: Extract<ParsedChartGroup, { kind: "scatter" }>,
): string {
  if (group.line === "smooth") {
    return group.markers ? "smoothMarker" : "smooth";
  }
  if (group.line === "straight") {
    return group.markers ? "lineMarker" : "line";
  }
  return "marker";
}

export function emitScatter(group: ParsedScatterGroup, { items, groupLabels }: GroupEmitContext): XmlElement {
      return el(
        "c:scatterChart",
        null,
        el("c:scatterStyle", { val: scatterStyle(group) }),
        group.varyColors === undefined
          ? undefined
          : el("c:varyColors", { val: group.varyColors }),
        items,
        groupLabels,
        el("c:axId", { val: group.axes.x.id }),
        el("c:axId", { val: group.axes.y.id }),
      );
}
