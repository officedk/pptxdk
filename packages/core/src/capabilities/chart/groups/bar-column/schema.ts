import { z } from "zod";

import { analysisLineSchema } from "../../analysis-lines.ts";
import {
  rawChartDataLabelsBaseSchema,
  categorySeriesInputSchema,
  rawCartesianCategoryDataSchema,
  rawChartCategoryAxisReferencesSchema,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import { type ColumnOrBarChartGroup } from "./types.ts";

const columnOrBarCommonFields = {
  varyColors: z.boolean().optional(),
  kind: z.enum(["column", "bar"]),
  data: rawCartesianCategoryDataSchema,
  series: z.array(categorySeriesInputSchema).min(1).readonly(),
  axes: rawChartCategoryAxisReferencesSchema.optional(),
  gapWidth: z.number().finite().min(0).max(500).optional(),
  overlap: z.number().finite().min(-100).max(100).optional(),
};

const ColumnOrBarUnstackedGroupSchema = z
  .strictObject({
    ...columnOrBarCommonFields,
    stacking: z.undefined().optional(),
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly();

const ColumnOrBarStackedGroupSchema = z
  .strictObject({
    ...columnOrBarCommonFields,
    seriesLines: analysisLineSchema.optional(),
    stacking: z.enum(["stacked", "percent"]),
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly();

const unstackedSchema = ColumnOrBarUnstackedGroupSchema.superRefine(
  validateCategoryGroupSeries,
);
const stackedSchema = ColumnOrBarStackedGroupSchema.superRefine(
  validateCategoryGroupSeries,
);
export const barColumnDeclaration = {
  shape: ColumnOrBarStackedGroupSchema.unwrap().shape,
  authorSchema: z.union([unstackedSchema, stackedSchema]),
  parse: (value: Record<string, unknown>) =>
    (value["stacking"] === undefined
      ? unstackedSchema
      : stackedSchema
    ).safeParse(value) as z.ZodSafeParseResult<ColumnOrBarChartGroup>,
};
