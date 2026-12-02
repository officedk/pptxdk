import { z } from "zod";

import {
  rawChartDataLabelsBaseSchema,
  categorySeriesInputSchema,
  rawSharedCategoryDataSchema,
  rawChartCategoryAxisReferencesSchema,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import { type LineChartGroup, type AreaChartGroup } from "./types.ts";

const LineChartGroupRawSchema = z
  .strictObject({
    varyColors: z.boolean().optional(),
    kind: z.literal("line"),
    data: rawSharedCategoryDataSchema,
    series: z.array(categorySeriesInputSchema).min(1).readonly(),
    axes: rawChartCategoryAxisReferencesSchema.optional(),
    stacking: z.enum(["stacked", "percent"]).optional(),
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly()
  .superRefine((group, ctx) => {
    validateCategoryGroupSeries(group, ctx);
  });

export const lineChartGroupSchema =
  LineChartGroupRawSchema as unknown as z.ZodType<LineChartGroup>;

const AreaChartGroupRawSchema = z
  .strictObject({
    varyColors: z.boolean().optional(),
    kind: z.literal("area"),
    data: rawSharedCategoryDataSchema,
    series: z.array(categorySeriesInputSchema).min(1).readonly(),
    axes: rawChartCategoryAxisReferencesSchema.optional(),
    stacking: z.enum(["stacked", "percent"]).optional(),
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly()
  .superRefine((group, ctx) => {
    validateCategoryGroupSeries(group, ctx);
  });

export const areaChartGroupSchema =
  AreaChartGroupRawSchema as unknown as z.ZodType<AreaChartGroup>;

export const lineDeclaration = {
  shape: LineChartGroupRawSchema.unwrap().shape,
  parse: (value: unknown) => lineChartGroupSchema.safeParse(value),
};
export const areaDeclaration = {
  shape: AreaChartGroupRawSchema.unwrap().shape,
  parse: (value: unknown) => areaChartGroupSchema.safeParse(value),
};
