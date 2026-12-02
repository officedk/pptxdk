import type { XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  categoryAxes,
  normalizeCategoryData,
  readCategoryGroup,
} from "../../chart-import-category.ts";
import {
  narrowGroupDataLabels,
  type ChartImportContext,
  type GroupImportAxes,
  type NativeChartTextStyle,
} from "../../chart-import-fields.ts";
import {
  readAnalysisLine,
  readUpDownBars,
} from "../../native-analysis-lines.ts";
import { invalidPriceObservation } from "./prices.ts";

export function readStockGroup(
  cursor: XmlElementCursor,
  style: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  return {
    ...readCategoryGroup(cursor, style, ctx, "stock"),
    dropLines: readAnalysisLine(cursor, "dropLines", ctx),
    hiLowLines: readAnalysisLine(cursor, "hiLowLines", ctx) ?? false,
    upDownBars: readUpDownBars(cursor, ctx),
  };
}

export function buildStockGroup(
  group: ReturnType<typeof readStockGroup>,
  context: GroupImportAxes,
) {
  const { data, normalizedSeries } = normalizeCategoryData(group, context);
  const prices = normalizedSeries.map(
    ({ name, values, marker, points, dataLabels }) => ({
      name,
      values: [...values],
      marker,
      points,
      dataLabels,
    }),
  );
  const count = prices[0]!.values.length;
  for (let index = 0; index < count; index++) {
    const observation = prices.map((price) => price.values[index] ?? null);
    if (!invalidPriceObservation(observation)) continue;
    for (const price of prices) price.values[index] = null;
    context.diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { ...context.chartLocation, xpath: group.xpath },
      attributeOrElement: "c:val",
      rawValue: JSON.stringify({ categoryIndex: index, values: observation }),
    });
  }
  const [high, low, close] = prices.slice(-3);
  return {
    kind: "stock",
    data,
    axes: categoryAxes(group, context),
    high,
    low,
    close,
    ...(prices.length === 4
      ? { open: prices[0], upDownBars: group.upDownBars ?? false }
      : {}),
    dropLines: group.dropLines,
    hiLowLines: group.hiLowLines,
    dataLabels: narrowGroupDataLabels(group.dataLabels, [
      "top",
      "left",
      "bottom",
      "right",
      "center",
    ]),
  };
}
