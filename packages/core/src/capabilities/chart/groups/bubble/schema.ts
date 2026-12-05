import { z } from "zod";

import { chartFillSchema } from "../../chart-fill.ts";
import {
  scatterDataLabelsObjectSchema,
  chartSeriesValuesSchema,
  chartLineSchema,
  chartTrendlineSchema,
  scatterErrorBarsSchema,
  scatterDataLabelOverrideSchema,
  chartSeriesFormatFields,
  rawScatterDataSchema,
  rawChartXYAxisReferencesSchema,
  validatePointIndexKeys,
  validateDataLabelSettingsForKind,
  validateErrorBarsForKind,
  validateTrendlinesForGroup,
} from "../../chart-schema-fields.ts";
import type { BubbleChartGroup } from "./types.ts";

const style = {
  color: chartFillSchema.optional(),
  line: chartLineSchema.optional(),
  invertIfNegative: z.boolean().optional(),
};
const bubblePointSchema = z.strictObject({
  ...style,
  dataLabels: z
    .union([z.literal(false), scatterDataLabelOverrideSchema])
    .optional(),
});
const bubbleSeriesSchema = z.strictObject({
  ...style,
  name: chartSeriesFormatFields.name,
  x: chartSeriesValuesSchema,
  y: chartSeriesValuesSchema,
  size: chartSeriesValuesSchema,
  dataLabels: z
    .union([z.literal(false), scatterDataLabelsObjectSchema])
    .optional(),
  points: z.record(z.string(), bubblePointSchema).readonly().optional(),
  trendlines: z.array(chartTrendlineSchema).readonly().optional(),
  errorBars: scatterErrorBarsSchema.optional(),
});

const rawBubbleGroupSchema = z
  .strictObject({
    varyColors: z.boolean().optional(),
    kind: z.literal("bubble"),
    data: rawScatterDataSchema,
    series: z.array(bubbleSeriesSchema).min(1).readonly(),
    axes: rawChartXYAxisReferencesSchema.optional(),
    bubbleScale: z.int().min(0).max(300).optional(),
    sizeRepresents: z.enum(["area", "width"]).optional(),
    showNegativeBubbles: z.boolean().optional(),
    dataLabels: z
      .union([z.literal(false), scatterDataLabelsObjectSchema.readonly()])
      .optional(),
  })
  .readonly()
  .superRefine((group, ctx) => {
    validateDataLabelSettingsForKind(
      group.dataLabels,
      "bubble",
      undefined,
      ctx,
      ["dataLabels"],
      false,
    );
    for (const [seriesIndex, item] of group.series.entries()) {
      const seriesPath = ["series", seriesIndex] as const;
      validateDataLabelSettingsForKind(
        item.dataLabels,
        "bubble",
        undefined,
        ctx,
        [...seriesPath, "dataLabels"],
        false,
      );
      validatePointIndexKeys(
        item.points,
        item.x.length,
        item.name,
        ctx,
        seriesPath,
      );
      if (item.points !== undefined) {
        for (const [rawIndex, point] of Object.entries(item.points)) {
          validateDataLabelSettingsForKind(
            point.dataLabels,
            "bubble",
            undefined,
            ctx,
            [...seriesPath, "points", rawIndex, "dataLabels"],
            false,
          );
        }
      }
      if (item.errorBars !== undefined) {
        validateErrorBarsForKind(
          item.errorBars.x,
          "bubble",
          item.x.length,
          ctx,
          [...seriesPath, "errorBars", "x"],
        );
        validateErrorBarsForKind(
          item.errorBars.y,
          "bubble",
          item.y.length,
          ctx,
          [...seriesPath, "errorBars", "y"],
        );
      }
      validateTrendlinesForGroup(
        item.trendlines,
        "bubble",
        undefined,
        item.x.length,
        item.x.flatMap((xValue, pointIndex) => {
          const yValue = item.y[pointIndex];
          return xValue === null || yValue === null || yValue === undefined
            ? []
            : [{ x: xValue, y: yValue }];
        }),
        ctx,
        [...seriesPath, "trendlines"],
      );
    }
  });

const bubbleChartGroupSchema: z.ZodType<BubbleChartGroup> =
  rawBubbleGroupSchema;

export const bubbleDeclaration = {
  shape: rawBubbleGroupSchema.unwrap().shape,
  authorSchema: rawBubbleGroupSchema,
  parse: (value: unknown) => bubbleChartGroupSchema.safeParse(value),
};
