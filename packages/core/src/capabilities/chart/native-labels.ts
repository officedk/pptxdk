import { isCircularGroup } from "#chart/circular-kind.ts";
import type { ThemeContext } from "#/kernel/capability.ts";

import {
  chartDataLabelPositions,
  type ChartDataLabelField,
  hasAutomaticDataLabels,
  hasVisibleSeriesDataLabels,
  mergeDataLabels,
} from "./chart-labels.ts";
import type {
  ParsedChart,
  ParsedChartGroup,
  ParsedChartSeries,
  ParsedBubbleSeries,
  ParsedScatterSeries,
} from "./chart-model.ts";
import type {
  ChartDataLabelSettings,
  ChartKind,
  ChartPoint,
} from "./chart-types.ts";
import { chartLine, transparent } from "./native-style.ts";
import {
  sheet,
  columnName,
  type SeriesCells,
  seriesCells,
} from "./workbook.ts";
import { type XmlElement, el, raw } from "./xml-tree.ts";

// Microsoft chart extensions used only by independent doughnut category labels.
const c15Namespace = "http://schemas.microsoft.com/office/drawing/2012/chart";

const categoryRangeExtensionUri = "{02D57815-91ED-43cb-92C2-25804820EDAC}";

const dataLabelRangeExtensionUri = "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}";

type CategoryLabelRange = {
  /** Workbook range matching the series-owned ordered categories. */
  readonly formula: string;
  readonly categories: readonly string[];
};

export type ChartTextStyleXml = {
  readonly chart: string;
  readonly title?: { readonly text: string; readonly properties: string };
  readonly dataTable?: string;
  readonly legend?: string;
  readonly legendEntries?: ReadonlyMap<number, string>;
  readonly displayUnitLabels?: ReadonlyMap<string, string>;
  readonly axisTitles?: ReadonlyMap<string, string>;
  readonly axisStyles?: ReadonlyMap<string, string>;
  readonly groupDataLabels?: ReadonlyMap<number, string>;
  readonly seriesDataLabels?: ReadonlyMap<number, string>;
  readonly pointLabels?: ReadonlyMap<string, PointLabelXml>;
  readonly trendlineLabels?: ReadonlyMap<string, PointLabelXml>;
};

export type PointLabelXml = {
  readonly properties: string;
  readonly customText?: string;
};

function categoryLabelFieldExtension(enabled: boolean): XmlElement {
  return el(
    "c:extLst",
    null,
    el(
      "c:ext",
      { uri: dataLabelRangeExtensionUri, "xmlns:c15": c15Namespace },
      el("c15:showDataLabelsRange", { val: enabled }),
    ),
  );
}

export function categoryRangeExtension(range: CategoryLabelRange): XmlElement {
  return el(
    "c:extLst",
    null,
    el(
      "c:ext",
      { uri: categoryRangeExtensionUri, "xmlns:c15": c15Namespace },
      el(
        "c15:datalabelsRange",
        null,
        el("c15:f", null, range.formula),
        el(
          "c15:dlblRangeCache",
          null,
          el("c:ptCount", { val: range.categories.length }),
          range.categories.map((category, index) =>
            el("c:pt", { idx: index }, el("c:v", null, category)),
          ),
        ),
      ),
    ),
  );
}

function categoryLabelsEnabled(
  labels: false | ChartDataLabelSettings | undefined,
): boolean {
  return labels !== undefined && labels !== false && labels.category === true;
}

export function dataLabels(
  group: ParsedChartGroup,
  series: ParsedChartSeries | ParsedScatterSeries | ParsedBubbleSeries,
  groupIndex: number,
  textStyles: ChartTextStyleXml,
  theme: ThemeContext,
  categoryRange?: CategoryLabelRange,
): XmlElement | undefined {
  const seriesLabels = mergeDataLabels(group.dataLabels, series.dataLabels);
  const hasPosition =
    group.kind === "column" ||
    group.kind === "bar" ||
    group.kind === "line" ||
    group.kind === "pie" || group.kind === "pieOfPie" || group.kind === "barOfPie" ||
    group.kind === "scatter" ||
    group.kind === "bubble";
  const leaderLineSettings = (labels: ChartDataLabelSettings) => {
    if (labels.leaderLines === undefined) return [];
    const visible = hasVisibleSeriesDataLabels(
      group.kind,
      labels,
      series.points,
    );
    if (labels.leaderLines === false) {
      // Keep the series display group valid when it contains no active labels.
      return visible ? [el("c:showLeaderLines", { val: false })] : [];
    }
    if (!visible) return [];
    return [
      el("c:showLeaderLines", { val: true }),
      el(
        "c:leaderLines",
        null,
        typeof labels.leaderLines === "object"
          ? el("c:spPr", null, chartLine(labels.leaderLines, theme))
          : undefined,
      ),
    ];
  };
  const settings = (
    labels: ChartDataLabelSettings,
    textStyle: string | undefined,
    includeLeaderLines: boolean,
    categoryField: boolean,
    local?: ChartDataLabelSettings,
  ) => {
    // An ordinary point must still follow a series switch that the point did not author.
    const inherits = (field: ChartDataLabelField) =>
      local !== undefined &&
      labels.text === undefined &&
      local[field] === undefined &&
      labels[field] === true;
    const horizontal =
      group.kind === "scatter" || group.kind === "bubble"
        ? "xValue"
        : "category";
    return [
      labels.numberFormat === undefined
        ? undefined
        : el("c:numFmt", {
            formatCode: labels.numberFormat,
            sourceLinked: false,
          }),
      transparent(),
      raw(textStyle),
      labels.position === undefined || !hasPosition
        ? undefined
        : el("c:dLblPos", {
            val: chartDataLabelPositions[labels.position],
          }),
      el("c:showLegendKey", { val: false }),
      inherits("value")
        ? undefined
        : el("c:showVal", {
            // Desktop Office requires one display flag even when c:tx supplies the text.
            val:
              labels.value === true ||
              (labels.text !== undefined &&
                !hasAutomaticDataLabels(group.kind, labels)),
          }),
      // Scatter showCatName displays the horizontal X value; category charts keep category labels.
      inherits(horizontal)
        ? undefined
        : el("c:showCatName", {
            val:
              categoryRange === undefined
                ? ((group.kind === "scatter" || group.kind === "bubble"
                    ? labels.xValue
                    : labels.category) ?? false)
                : false,
          }),
      inherits("seriesName")
        ? undefined
        : el("c:showSerName", { val: labels.seriesName ?? false }),
      // Persist percentage labels as disabled where the chart model cannot enable them.
      inherits("percent")
        ? undefined
        : el("c:showPercent", {
            val:
              isCircularGroup(group)
                ? (labels.percent ?? false)
                : false,
          }),
      el("c:showBubbleSize", { val: false }),
      labels.separator === undefined
        ? undefined
        : el("c:separator", null, labels.separator),
      includeLeaderLines ? leaderLineSettings(labels) : undefined,
      categoryField && !inherits("category")
        ? categoryLabelFieldExtension(categoryLabelsEnabled(labels))
        : undefined,
    ];
  };
  const seriesStyle =
    textStyles.seriesDataLabels?.get(series.seriesIndex) ??
    textStyles.groupDataLabels?.get(groupIndex);
  const pointBase = seriesLabels === false ? {} : seriesLabels;
  const pointLabels = Object.entries<ChartPoint>(series.points ?? {}).flatMap(
    ([pointIndex, point]) => {
      if (point.dataLabels === undefined) {
        return [];
      }
      const index = Number(pointIndex);
      const effective = mergeDataLabels(pointBase, point.dataLabels);
      if (effective === false) {
        return [
          el(
            "c:dLbl",
            null,
            el("c:idx", { val: index }),
            el("c:delete", { val: true }),
          ),
        ];
      }
      if (effective === undefined) return [];
      const pointText = textStyles.pointLabels?.get(
        `${series.seriesIndex}:${pointIndex}`,
      );
      const style = pointText?.properties ?? seriesStyle;
      return [
        el(
          "c:dLbl",
          null,
          el("c:idx", { val: index }),
          raw(pointText?.customText),
          settings(
            effective,
            style,
            false,
            categoryRange !== undefined,
            point.dataLabels || undefined,
          ),
        ),
      ];
    },
  );
  const base =
    seriesLabels === false
      ? pointLabels.length > 0
        ? {}
        : false
      : (seriesLabels ?? (pointLabels.length > 0 ? {} : undefined));
  if (base === undefined) return undefined;
  if (base === false) {
    return el("c:dLbls", null, el("c:delete", { val: true }));
  }
  return el(
    "c:dLbls",
    null,
    pointLabels,
    settings(base, seriesStyle, true, categoryRange !== undefined),
  );
}

export function categoryLabelRange(
  group: Extract<
    ParsedChartGroup,
    { kind: Exclude<ChartKind, "scatter" | "bubble"> }
  >,
  series: ParsedChartSeries,
  cells: SeriesCells,
): CategoryLabelRange | undefined {
  if (
    group.kind !== "doughnut" ||
    group.data.kind !== "independent-categories" ||
    series.categories.length === 0
  ) {
    return undefined;
  }
  const seriesLabels = mergeDataLabels(group.dataLabels, series.dataLabels);
  const pointBase = seriesLabels === false ? {} : seriesLabels;
  const seriesNeedsLabels = categoryLabelsEnabled(seriesLabels);
  const pointNeedsLabels = Object.values(series.points ?? {}).some((point) =>
    categoryLabelsEnabled(mergeDataLabels(pointBase, point.dataLabels)),
  );
  if (!seriesNeedsLabels && !pointNeedsLabels) return undefined;
  const categoryColumn = columnName(cells.categoryColumn);
  return {
    formula: `${sheet}!$${categoryColumn}$2:$${categoryColumn}$${cells.rows + 1}`,
    categories: series.categories,
  };
}

export function chartUsesCategoryLabelRange(parsed: ParsedChart): boolean {
  for (const group of parsed.groups) {
    if (group.kind === "scatter" || group.kind === "bubble") continue;
    if (
      group.kind !== "doughnut" ||
      group.data.kind !== "independent-categories"
    ) {
      continue;
    }
    for (const series of group.series) {
      if (
        categoryLabelRange(group, series, seriesCells(group, series)) !==
        undefined
      ) {
        return true;
      }
    }
  }
  return false;
}
