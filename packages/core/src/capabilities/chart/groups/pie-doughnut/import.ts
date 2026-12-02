import { C_NS, XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  type ImportedCategorySeriesDraft,
  readCategoryGroup,
  normalizeCategoryData,
} from "../../chart-import-category.ts";
import {
  readIntVal,
  type ChartImportContext,
  type NativeChartTextStyle,
  narrowGroupDataLabels,
  trimSeriesPointsToLength,
  type GroupImportAxes,
} from "../../chart-import-fields.ts";
import {
  hasVisibleSeriesDataLabels,
  mergeDataLabels,
} from "../../chart-labels.ts";
import {
  type ChartDataLabelSettings,
  type ChartDataLabels,
} from "../../chart-schemas.ts";

function sameStringArray(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((item, idx) => item === b[idx]);
}

/** Resolves leader-line visibility once the final point indexes are known. */
function normalizeCircularLeaderLines<
  T extends Pick<ImportedCategorySeriesDraft, "dataLabels" | "points">,
>(
  kind: "pie" | "doughnut",
  series: readonly T[],
  groupLabels: false | ChartDataLabelSettings | undefined,
) {
  if (
    (!groupLabels || groupLabels.leaderLines === undefined) &&
    !series.some(
      ({ dataLabels }) => dataLabels && dataLabels.leaderLines !== undefined,
    )
  ) {
    return { series, dataLabels: groupLabels };
  }
  const withVisibility = series.map((item) => {
    const labels = mergeDataLabels(groupLabels, item.dataLabels);
    const visible = hasVisibleSeriesDataLabels(kind, labels, item.points);
    return { item, visible };
  });
  const dataLabels = withVisibility.some(({ visible }) => visible)
    ? groupLabels
    : omitLeaderLines(groupLabels);
  const enabledGroupLines = dataLabels && dataLabels.leaderLines;
  return {
    dataLabels,
    series: withVisibility.map(({ item, visible }) => {
      const labels = item.dataLabels;
      if (visible || labels === false) return item;
      const normalized = enabledGroupLines
        ? { ...labels, leaderLines: false }
        : omitLeaderLines(labels);
      if (normalized === labels) return item;
      const { dataLabels: _labels, ...rest } = item;
      return normalized === undefined
        ? rest
        : { ...rest, dataLabels: normalized };
    }),
  };
}

function omitLeaderLines(
  labels: false | ChartDataLabelSettings | undefined,
): false | ChartDataLabelSettings | undefined {
  if (!labels || labels.leaderLines === undefined) return labels;
  const { leaderLines: _leaderLines, ...remaining } = labels;
  return Object.keys(remaining).length === 0 ? undefined : remaining;
}

export function readPieDoughnutGroup(
  groupCursor: XmlElementCursor,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  const kind = groupCursor.localName === "pieChart" ? "pie" : "doughnut";
  let firstSliceAngle: number | undefined;
  let holeSize: number | undefined;
  const ang = readIntVal(groupCursor.child(C_NS, "firstSliceAng"));
  if (ang !== undefined && ang >= 0 && ang <= 360) firstSliceAngle = ang;
  if (kind === "doughnut") {
    const hs = readIntVal(groupCursor.child(C_NS, "holeSize"));
    if (hs !== undefined && hs >= 10 && hs <= 90) holeSize = hs;
  }
  return {
    ...readCategoryGroup(groupCursor, inheritedChartStyle, ctx, kind),
    firstSliceAngle,
    holeSize,
  };
}
export function buildPieDoughnutGroup(
  group: ReturnType<typeof readPieDoughnutGroup>,
  context: GroupImportAxes,
) {
  const { chartLocation, diagnostics } = context;
  if (group.kind === "doughnut") {
    const isIndependent =
      group.series.some((s) => s.datalabelsRange !== undefined) ||
      (group.series.length > 1 &&
        group.series.some(
          (s) =>
            (s.categoryFormula !== undefined &&
              group.series[0]?.categoryFormula !== undefined &&
              s.categoryFormula !== group.series[0].categoryFormula) ||
            !sameStringArray(s.categories, group.series[0]?.categories ?? []),
        ));

    if (isIndependent) {
      const series = group.series.map((item) => {
        const cats = item.datalabelsRange ?? item.categories;
        const values = (
          item.values.length === cats.length
            ? item.values
            : cats.map((_, idx) => item.values[idx] ?? null)
        ).map((v) => (v !== null && v < 0 ? null : v));
        const trimmedPoints = trimSeriesPointsToLength(
          item.points,
          cats.length,
          chartLocation,
          diagnostics,
        );
        return {
          name: item.name,
          categories: cats,
          values,
          ...(item.color === undefined ? {} : { color: item.color }),
          ...(item.line === undefined ? {} : { line: item.line }),
          ...(item.explosion === undefined
            ? {}
            : { explosion: item.explosion }),
          ...(item.dataLabels === undefined
            ? {}
            : { dataLabels: item.dataLabels }),
          ...(trimmedPoints === undefined ? {} : { points: trimmedPoints }),
        };
      });
      const normalized = normalizeCircularLeaderLines(
        group.kind,
        series,
        group.dataLabels,
      );
      const indDoughnutLabels = narrowGroupDataLabels(
        normalized.dataLabels,
        [],
      );
      return {
        ...(group.varyColors === undefined
          ? {}
          : { varyColors: group.varyColors }),
        kind: "doughnut",
        data: { kind: "independent-categories" },
        series: normalized.series,
        ...(group.firstSliceAngle === undefined
          ? {}
          : { firstSliceAngle: group.firstSliceAngle }),
        ...(group.holeSize === undefined ? {} : { holeSize: group.holeSize }),
        ...(indDoughnutLabels === undefined
          ? {}
          : {
              dataLabels: indDoughnutLabels as
                | false
                | (Omit<ChartDataLabels, "position"> & {
                    readonly position?: never;
                  }),
            }),
      };
    }
  }

  const { domain, normalizedSeries } = normalizeCategoryData(group, context);
  if (group.kind === "pie") {
    const normalized = normalizeCircularLeaderLines(
      group.kind,
      normalizedSeries,
      group.dataLabels,
    );
    const pieLabels = narrowGroupDataLabels(normalized.dataLabels, [
      "center",
      "insideEnd",
      "outsideEnd",
      "bestFit",
    ]);
    return {
      ...(group.varyColors === undefined
        ? {}
        : { varyColors: group.varyColors }),
      kind: "pie",
      data: { kind: "shared-categories", categories: domain },
      series: normalized.series,
      ...(group.firstSliceAngle === undefined
        ? {}
        : { firstSliceAngle: group.firstSliceAngle }),
      ...(pieLabels === undefined ? {} : { dataLabels: pieLabels }),
    };
  }

  const normalized = normalizeCircularLeaderLines(
    group.kind,
    normalizedSeries,
    group.dataLabels,
  );
  const doughnutLabels = narrowGroupDataLabels(normalized.dataLabels, []);
  return {
    ...(group.varyColors === undefined ? {} : { varyColors: group.varyColors }),
    kind: "doughnut",
    data: { kind: "shared-categories", categories: domain },
    series: normalized.series,
    ...(group.firstSliceAngle === undefined
      ? {}
      : { firstSliceAngle: group.firstSliceAngle }),
    ...(group.holeSize === undefined ? {} : { holeSize: group.holeSize }),
    ...(doughnutLabels === undefined
      ? {}
      : {
          dataLabels: doughnutLabels as
            | false
            | (Omit<ChartDataLabels, "position"> & {
                readonly position?: never;
              }),
        }),
  };
}
