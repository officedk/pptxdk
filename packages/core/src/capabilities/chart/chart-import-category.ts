import { z } from "zod";

import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";
import { isOfPieKind, isCircularKind } from "#chart/circular-kind.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import { readChartFill, type ChartFill } from "./chart-fill.ts";
import {
  consumeSubtree,
  readBoolVal,
  readBubbleHighlight,
  readIntVal,
  readChartSpPr,
  readSeriesSpPr,
  readLineFromSpPr,
  consumeBenignChartSpPr,
  type ChartImportContext,
  type NativeChartTextStyle,
  cascadeChartStyle,
  readStringDataSource,
  readNumericDataSource,
  readSeriesName,
  readMarkerElement,
  mergeCategoryFlags,
  categoryLabelOverride,
  type ImportedDataLabelsResult,
  readDataLabelsElement,
  readEffectivePointLabels,
  readSeriesTrendlines,
  readCategoryErrorBars,
  readSeriesDataLabelRange,
  reportInvalidGroupPointLabelIndexes,
  trimSeriesPointsToLength,
  alignCustomErrorBars,
  filterValidTrendlines,
  type GroupImportAxes,
  readGroupHeader,
} from "./chart-import-fields.ts";
import { hasVisibleSeriesDataLabels, mergeDataLabels } from "./chart-labels.ts";
import {
  type ChartDataLabelSettings,
  type ChartErrorBars,
  type ChartKind,
  type ChartLine,
  type ChartMarker,
  type ChartPoint,
  type ChartTrendline,
} from "./chart-schema-fields.ts";
import { isoFromSerial, type IsoDateString } from "./date-axis.ts";

const GroupingSchema = z.object({
  val: z.enum(["clustered", "stacked", "percentStacked", "standard"]),
});
export type ImportedCategorySeriesDraft = {
  readonly invertIfNegative?: boolean;
  readonly order: number;
  readonly name: string;
  readonly categories: readonly string[];
  readonly nativeCategories: readonly string[];
  readonly categoryFormula?: string;
  readonly values: readonly (number | null)[];
  readonly color?: ChartFill;
  readonly line?: ChartLine;
  readonly explosion?: number;
  readonly marker?: boolean | ChartMarker;
  readonly smooth?: boolean;
  readonly dataLabels?: false | ChartDataLabelSettings;
  readonly points?: Readonly<Record<number, ChartPoint>>;
  readonly trendlines?: readonly ChartTrendline[];
  readonly errorBars?: ChartErrorBars;
  readonly datalabelsRange?: readonly string[];
};

function readSeriesCategoryData(
  ser: XmlElementCursor,
  ctx: ChartImportContext,
) {
  const catCursor = ser.child(C_NS, "cat");
  const categories =
    catCursor === undefined
      ? { values: [] }
      : readStringDataSource(catCursor, ctx);
  const range = readSeriesDataLabelRange(ser, ctx);
  return {
    categories,
    range,
    categoryRange:
      range?.formula !== undefined && range.formula === categories.formula,
  };
}

function readCategoryShape(
  spPr: XmlElementCursor,
  fillable: boolean,
  ctx: ChartImportContext,
): { color?: ChartFill; line?: ChartLine } {
  if (!fillable) return readSeriesSpPr(spPr);
  const color = readChartFill(spPr, ctx);
  const { line } = readLineFromSpPr(spPr);
  consumeBenignChartSpPr(spPr);
  return {
    ...(color === undefined ? {} : { color }),
    ...(line === undefined ? {} : { line }),
  };
}

function readCategorySeries(
  serCursor: XmlElementCursor,
  kind: Exclude<ChartKind, "scatter">,
  fallbackIndex: number,
  source: ReturnType<typeof readSeriesCategoryData>,
  stacking: "stacked" | "percent" | undefined,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  chartStyle: NativeChartTextStyle | undefined,
  groupLabels: ImportedDataLabelsResult | undefined,
  ctx: ChartImportContext,
  filledRadar: boolean,
): ImportedCategorySeriesDraft {
  const idx = readIntVal(serCursor.child(C_NS, "idx")) ?? fallbackIndex;
  const order = readIntVal(serCursor.child(C_NS, "order")) ?? idx;
  const nativeName = readSeriesName(serCursor.child(C_NS, "tx"));
  const name = nativeName?.trim() ? nativeName : `Series ${fallbackIndex + 1}`;

  const lineSeries =
    kind === "line" || kind === "stock" || (kind === "radar" && !filledRadar);
  const spPr = readChartSpPr(serCursor, ctx, !lineSeries);
  const { color, line } =
    spPr === undefined ? {} : readCategoryShape(spPr, !lineSeries, ctx);

  const bar = kind === "column" || kind === "bar";
  const invertIfNegative = readBoolVal(
    serCursor.child(C_NS, "invertIfNegative"),
    true,
  );

  const markerCursor = serCursor.child(C_NS, "marker");
  const importedMarker =
    markerCursor === undefined
      ? undefined
      : readMarkerElement(markerCursor, ctx);
  const marker = lineSeries ? importedMarker : undefined;

  const explosionCursor = serCursor.child(C_NS, "explosion");
  const explosionVal = readIntVal(explosionCursor);
  const explosion =
    isCircularKind(kind) && explosionVal !== undefined && explosionVal >= 0
      ? explosionVal
      : undefined;

  const pointsRecord: Record<number, ChartPoint> = {};
  for (const dPt of serCursor.children(C_NS, "dPt")) {
    const pointIdx = readIntVal(dPt.child(C_NS, "idx"));
    const inv = readBoolVal(dPt.child(C_NS, "invertIfNegative"), true);
    readBubbleHighlight(dPt, ctx);
    const pMarkerCursor = dPt.child(C_NS, "marker");
    const importedPointMarker =
      pMarkerCursor === undefined
        ? undefined
        : readMarkerElement(pMarkerCursor, ctx);
    const pMarker = lineSeries ? importedPointMarker : undefined;
    const pExplosionVal = readIntVal(dPt.child(C_NS, "explosion"));
    const pExplosion =
      isCircularKind(kind) && pExplosionVal !== undefined && pExplosionVal >= 0
        ? pExplosionVal
        : undefined;
    const fillable = !lineSeries && kind !== "area";
    const pSpPr = readChartSpPr(dPt, ctx, fillable);
    const pStyle =
      pSpPr === undefined ? {} : readCategoryShape(pSpPr, fillable, ctx);
    consumeSubtree(dPt);
    if (pointIdx !== undefined && pointIdx >= 0) {
      const pointColor = kind === "area" ? undefined : pStyle.color;
      if (
        pointColor !== undefined ||
        pStyle.line !== undefined ||
        (bar && inv !== undefined) ||
        pMarker !== undefined ||
        pExplosion !== undefined
      ) {
        pointsRecord[pointIdx] = {
          ...(bar && inv !== undefined ? { invertIfNegative: inv } : {}),
          ...(pointColor === undefined ? {} : { color: pointColor }),
          ...(pStyle.line === undefined ? {} : { line: pStyle.line }),
          ...(pMarker === undefined ? {} : { marker: pMarker }),
          ...(pExplosion === undefined ? {} : { explosion: pExplosion }),
        };
      }
    }
  }

  const dLblsCursor = serCursor.child(C_NS, "dLbls");
  let dLblsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          kind,
          false,
          inheritedChartStyle,
          ctx,
          groupLabels,
          false,
          stacking,
        );

  if (dLblsResult?.dataLabels !== false) {
    const groupSettings = groupLabels?.dataLabels || undefined;
    const category = categoryLabelOverride(
      mergeCategoryFlags(source.categoryRange, dLblsResult?.categoryFlags),
      mergeCategoryFlags(source.categoryRange, groupLabels?.categoryFlags),
      groupSettings?.category,
    );
    if (category !== undefined) {
      dLblsResult = {
        ...dLblsResult,
        pointLabels: dLblsResult?.pointLabels ?? new Map(),
        dataLabels: { ...dLblsResult?.dataLabels, category },
      };
    }
  }

  const catData = source.categories;

  const valCursor = serCursor.child(C_NS, "val");
  const valData =
    valCursor === undefined ? [] : readNumericDataSource(valCursor);

  const smoothCursor = serCursor.child(C_NS, "smooth");
  const smoothVal = readBoolVal(smoothCursor);
  const smooth = kind === "line" ? smoothVal : undefined;

  const fitPoints = valData.flatMap((y, valueIndex) =>
    y === null || !Number.isFinite(y) ? [] : [{ x: valueIndex + 1, y }],
  );
  const trendlines = readSeriesTrendlines(
    serCursor,
    kind,
    stacking,
    valData.length,
    fitPoints,
    chartStyle,
    ctx,
  );
  const errorBars = readCategoryErrorBars(serCursor, kind, valData.length, ctx);

  const datalabelsRange = source.range?.values;
  const categories =
    catData.values.length === 0 && valData.length > 0
      ? Array.from({ length: valData.length }, (_, i) => String(i + 1))
      : catData.values;
  // A doughnut ring has one editable category per point. A custom cell supplies
  // that category only where its range is on and the ordinary name is off.
  let ringCategories = source.categoryRange ? datalabelsRange : undefined;
  if (
    kind === "doughnut" &&
    !source.categoryRange &&
    datalabelsRange !== undefined
  ) {
    const group =
      groupLabels?.dataLabels !== false && dLblsResult?.dataLabels !== false
        ? groupLabels
        : undefined;
    const base = { ...group?.categoryFlags, ...dLblsResult?.categoryFlags };
    ringCategories = categories.map((category, index) => {
      const groupPoint = group?.pointLabels.get(index);
      const seriesPoint = dLblsResult?.pointLabels.get(index);
      const flags = {
        ...base,
        ...groupPoint?.categoryFlags,
        ...seriesPoint?.categoryFlags,
      };
      return flags.range &&
        !flags.name &&
        (seriesPoint?.settings ?? groupPoint?.settings) !== false
        ? (datalabelsRange[index] ?? category)
        : category;
    });
  }
  const pointCount = Math.max(categories.length, valData.length);
  const total = isCircularKind(kind)
    ? valData.reduce<number>((sum, value) => sum + Math.max(0, value ?? 0), 0)
    : 0;
  for (const [index, dataLabels] of readEffectivePointLabels(
    kind,
    groupLabels,
    dLblsResult,
    pointCount + (isOfPieKind(kind) ? 1 : 0),
    inheritedChartStyle,
    serCursor.xpath,
    (index) => ({
      seriesName: name,
      category: categories[index],
      value: valData[index],
      percent: total > 0 ? (valData[index] ?? 0) / total : undefined,
      cellRange: datalabelsRange?.[index],
    }),
    ctx,
    source.categoryRange,
  )) {
    pointsRecord[index] = { ...pointsRecord[index], dataLabels };
  }
  const normalizedPoints: Record<number, ChartPoint> = {};
  for (const [key, pt] of Object.entries(pointsRecord)) {
    const numKey = Number(key);
    if (numKey >= 0 && Number.isSafeInteger(numKey)) {
      normalizedPoints[numKey] = pt;
    }
  }

  const seriesDataLabels = dLblsResult?.dataLabels;
  return {
    order,
    name,
    categories,
    nativeCategories: catData.values,
    ...(catData.formula === undefined
      ? {}
      : { categoryFormula: catData.formula }),
    values: valData,
    ...(bar && invertIfNegative !== undefined ? { invertIfNegative } : {}),
    ...(color === undefined ? {} : { color }),
    ...(line === undefined ? {} : { line }),
    ...(explosion === undefined ? {} : { explosion }),
    ...(marker === undefined ? {} : { marker }),
    ...(smooth === undefined ? {} : { smooth }),
    ...(seriesDataLabels === undefined ? {} : { dataLabels: seriesDataLabels }),
    ...(Object.keys(normalizedPoints).length === 0
      ? {}
      : { points: normalizedPoints }),
    ...(trendlines === undefined || pointCount === 0 ? {} : { trendlines }),
    ...(errorBars === undefined ? {} : { errorBars }),
    ...(ringCategories === undefined || ringCategories.length === 0
      ? {}
      : { datalabelsRange: ringCategories }),
  };
}

export function readStacking(
  groupCursor: XmlElementCursor,
): "stacked" | "percent" | undefined {
  const parsed = GroupingSchema.safeParse(
    groupCursor.child(C_NS, "grouping")?.attrsObject(["val"]),
  );
  if (parsed.success && parsed.data.val === "stacked") return "stacked";
  if (parsed.success && parsed.data.val === "percentStacked") return "percent";
  return undefined;
}

export function readCategoryGroup<
  const K extends Exclude<ChartKind, "scatter">,
>(
  groupCursor: XmlElementCursor,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
  kind: K,
  stacking?: "stacked" | "percent",
  filledRadar = false,
) {
  const nativeSeries = groupCursor.children(C_NS, "ser");
  if (isOfPieKind(kind)) {
    for (const extra of nativeSeries.slice(1)) {
      ctx.diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        namespaceUri: C_NS,
        localName: "ser",
        location: { ...ctx.location, xpath: extra.xpath },
      });
      consumeSubtree(extra);
    }
  }
  const seriesSources = (
    isOfPieKind(kind) ? nativeSeries.slice(0, 1) : nativeSeries
  ).map((ser) => ({ ser, source: readSeriesCategoryData(ser, ctx) }));
  const dLblsCursor = groupCursor.child(C_NS, "dLbls");
  const groupLabelsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          kind,
          true,
          inheritedChartStyle,
          ctx,
          undefined,
          seriesSources.every(({ source }) => source.categoryRange),
          stacking,
        );
  const groupLabels = groupLabelsResult?.dataLabels;
  const seriesBaseStyle = cascadeChartStyle(
    inheritedChartStyle,
    groupLabelsResult?.style,
  );

  const rawSeries = seriesSources
    .map(({ ser, source }, idx) =>
      readCategorySeries(
        ser,
        kind,
        idx,
        source,
        stacking,
        seriesBaseStyle,
        inheritedChartStyle,
        groupLabelsResult,
        ctx,
        filledRadar,
      ),
    )
    .toSorted((a, b) => a.order - b.order);
  reportInvalidGroupPointLabelIndexes(
    dLblsCursor,
    rawSeries.reduce(
      (max, series) =>
        Math.max(max, series.categories.length, series.values.length),
      0,
    ) + (isOfPieKind(kind) ? 1 : 0),
    ctx.location,
    ctx.diagnostics,
  );
  return {
    ...readGroupHeader(groupCursor),
    kind,
    series: rawSeries,
    ...(groupLabels === undefined ? {} : { dataLabels: groupLabels }),
  };
}

/** Resolves leader-line visibility once the final point indexes are known. */
export function normalizeCircularLeaderLines<
  T extends Pick<ImportedCategorySeriesDraft, "dataLabels" | "points">,
>(
  kind: "pie" | "doughnut" | "pieOfPie" | "barOfPie",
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

export function normalizeCategoryData(
  group: ReturnType<typeof readCategoryGroup>,
  context: GroupImportAxes,
) {
  const { chartLocation, diagnostics, sharedDomainByCatAxis } = context;
  const catAxisId = isCircularGroup(group) ? undefined : group.axisIds[0];
  const domain =
    (catAxisId !== undefined
      ? sharedDomainByCatAxis.get(catAxisId)
      : undefined) ??
    group.series.find((s) => s.categories.length > 0)?.categories ??
    [];

  const dateAxis =
    catAxisId !== undefined && context.dateAxisIds.has(catAxisId);
  const dates: IsoDateString[] = [];
  const keptIndices: number[] = [];
  if (dateAxis) {
    for (const [i, raw] of domain.entries()) {
      const serial = raw.trim() === "" ? NaN : Number(raw) + context.dateOffset;
      const day = isoFromSerial(serial);
      if (day !== undefined) {
        dates.push(day);
        keptIndices.push(i);
      }
      if (day === undefined || serial !== Math.floor(serial))
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: { ...chartLocation, xpath: group.xpath },
          attributeOrElement: "c:cat",
          rawValue: raw,
        });
    }
  }
  const normalizedSeries = (
    group.kind === "pie" ? group.series.slice(0, 1) : group.series
  ).map((item) => {
    const values =
      domain.length === 0
        ? []
        : item.values.length === domain.length
          ? item.values
          : domain.map((_, idx) => item.values[idx] ?? null);
    const safeValues = isCircularGroup(group)
      ? values.map((v) => (v !== null && v < 0 ? null : v))
      : values;
    const trimmedPoints = trimSeriesPointsToLength(
      item.points,
      domain.length + (isOfPieKind(group.kind) ? 1 : 0),
      chartLocation,
      diagnostics,
    );
    const trimmedTrendlines = filterValidTrendlines(
      item.trendlines,
      dateAxis ? dates.length : domain.length,
    );
    const alignedErrorBars = alignCustomErrorBars(
      item.errorBars,
      domain.length,
    );
    const points =
      dateAxis && trimmedPoints !== undefined
        ? Object.fromEntries(
            keptIndices.flatMap((oldIndex, index) => {
              const point = trimmedPoints[oldIndex];
              return point === undefined ? [] : [[index, point]];
            }),
          )
        : trimmedPoints;
    const bars =
      dateAxis && alignedErrorBars?.type === "custom"
        ? {
            ...alignedErrorBars,
            ...(alignedErrorBars.plus && {
              plus: keptIndices.map((i) => alignedErrorBars.plus![i] ?? null),
            }),
            ...(alignedErrorBars.minus && {
              minus: keptIndices.map((i) => alignedErrorBars.minus![i] ?? null),
            }),
          }
        : alignedErrorBars;
    return {
      name: item.name,
      values: dateAxis
        ? keptIndices.map((i) => safeValues[i] ?? null)
        : safeValues,
      ...(item.invertIfNegative === undefined
        ? {}
        : { invertIfNegative: item.invertIfNegative }),
      ...(item.color === undefined ? {} : { color: item.color }),
      ...(item.line === undefined ? {} : { line: item.line }),
      ...(item.explosion === undefined ? {} : { explosion: item.explosion }),
      ...(item.dataLabels === undefined ? {} : { dataLabels: item.dataLabels }),
      ...(item.marker === undefined ? {} : { marker: item.marker }),
      ...(item.smooth === undefined ? {} : { smooth: item.smooth }),
      ...(points === undefined ? {} : { points }),
      ...(trimmedTrendlines === undefined
        ? {}
        : { trendlines: trimmedTrendlines }),
      ...(bars === undefined ? {} : { errorBars: bars }),
    };
  });
  return {
    domain,
    data: dateAxis
      ? { kind: "date-categories" as const, dates }
      : { kind: "shared-categories" as const, categories: domain },
    normalizedSeries,
  };
}

export function categoryAxes(
  group: ReturnType<typeof readCategoryGroup>,
  { axisNameById }: GroupImportAxes,
) {
  const [catId, valId] = group.axisIds;
  const catName = catId === undefined ? undefined : axisNameById.get(catId);
  const valName = valId === undefined ? undefined : axisNameById.get(valId);
  return catName !== undefined && valName !== undefined && catName !== valName
    ? { category: catName, value: valName }
    : undefined;
}
