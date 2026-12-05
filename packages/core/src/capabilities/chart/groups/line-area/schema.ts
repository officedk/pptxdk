import { z } from "zod";

import { analysisLineSchema, upDownBarsSchema } from "../../analysis-lines.ts";
import {
  rawChartDataLabelsBaseSchema,
  categorySeriesInputSchema,
  rawCartesianCategoryDataSchema,
  rawChartCategoryAxisReferencesSchema,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import { type LineChartGroup, type AreaChartGroup } from "./types.ts";

const LineChartGroupRawSchema = z
  .strictObject({
    varyColors: z.boolean().optional(),
    kind: z.literal("line"),
    dropLines: analysisLineSchema.optional(),
    hiLowLines: analysisLineSchema.optional(),
    upDownBars: upDownBarsSchema.optional(),
    data: rawCartesianCategoryDataSchema,
    series: z.array(categorySeriesInputSchema).min(1).readonly(),
    axes: rawChartCategoryAxisReferencesSchema.optional(),
    stacking: z.enum(["stacked", "percent"]).optional(),
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly()
  .superRefine(validateCategoryGroupSeries);

const lineChartGroupSchema =
  LineChartGroupRawSchema as unknown as z.ZodType<LineChartGroup>;

const AreaChartGroupRawSchema = z
  .strictObject({
    varyColors: z.boolean().optional(),
    kind: z.literal("area"),
    dropLines: analysisLineSchema.optional(),
    data: rawCartesianCategoryDataSchema,
    series: z.array(categorySeriesInputSchema).min(1).readonly(),
    axes: rawChartCategoryAxisReferencesSchema.optional(),
    stacking: z.enum(["stacked", "percent"]).optional(),
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly()
  .superRefine(validateCategoryGroupSeries);

const areaChartGroupSchema =
  AreaChartGroupRawSchema as unknown as z.ZodType<AreaChartGroup>;

export const lineDeclaration = {
  shape: LineChartGroupRawSchema.unwrap().shape,
  authorSchema: LineChartGroupRawSchema,
  parse: (value: unknown) => lineChartGroupSchema.safeParse(value),
};
export const areaDeclaration = {
  shape: AreaChartGroupRawSchema.unwrap().shape,
  authorSchema: AreaChartGroupRawSchema,
  parse: (value: unknown) => areaChartGroupSchema.safeParse(value),
};
