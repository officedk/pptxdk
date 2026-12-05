import { z } from "zod";

import { analysisLineSchema, upDownBarsSchema } from "../../analysis-lines.ts";
import {
  addChartIssue,
  categorySeriesInputSchema,
  rawCartesianCategoryDataSchema,
  rawChartCategoryAxisReferencesSchema,
  chartMarkerOptionSchema,
  rawChartPointObject,
  rawChartDataLabelsBaseSchema,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import { invalidPriceObservation, orderedPrices } from "./prices.ts";
import type { StockChartGroup } from "./types.ts";

const price = categorySeriesInputSchema
  .unwrap()
  .pick({ name: true, values: true, dataLabels: true })
  .extend({
    marker: chartMarkerOptionSchema.optional(),
    points: z
      .record(
        z.string(),
        rawChartPointObject
          .pick({ dataLabels: true })
          .extend({ marker: chartMarkerOptionSchema.optional() }),
      )
      .optional(),
  });
const hlc = z.strictObject({
  kind: z.literal("stock"),
  data: rawCartesianCategoryDataSchema,
  axes: rawChartCategoryAxisReferencesSchema.optional(),
  high: price,
  low: price,
  close: price,
  dropLines: analysisLineSchema.optional(),
  hiLowLines: analysisLineSchema.optional(),
  dataLabels: z
    .union([z.literal(false), rawChartDataLabelsBaseSchema])
    .optional(),
});
const ohlc = hlc.extend({
  open: price,
  upDownBars: upDownBarsSchema.optional(),
});
const schema = z.union([ohlc, hlc]).superRefine((group, ctx) => {
  const series = orderedPrices(group);
  const count =
    group.data.kind === "date-categories"
      ? group.data.dates.length
      : group.data.categories.length;
  for (const slot of ["open", "high", "low", "close"] as const) {
    const price =
      slot === "open"
        ? "open" in group
          ? group.open
          : undefined
        : group[slot];
    if (price && price.values.length !== count) {
      addChartIssue(
        ctx,
        "invalid-observation-data",
        `Expected ${count} values for ${slot}`,
        [slot, "values"],
      );
      return;
    }
  }
  validateCategoryGroupSeries({ ...group, series }, ctx);
  for (let index = 0; index < group.close.values.length; index++) {
    const issue = invalidPriceObservation(
      series.map((price) => price.values[index] ?? null),
    );
    if (issue)
      addChartIssue(ctx, "invalid-observation-data", issue.message, [
        issue.role,
        "values",
        index,
      ]);
  }
});
export const stockDeclaration = {
  shape: ohlc.shape,
  authorSchema: schema,
  parse: (value: unknown) =>
    (schema as z.ZodType<StockChartGroup>).safeParse(value),
};
