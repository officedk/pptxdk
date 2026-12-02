import { z } from "zod";

import {
  maximumExplosionForCurrentValidationProfile,
  isPlainRecord,
  roundedIntInRangeSchema,
  rawChartDataLabelsBaseSchema,
  categorySeriesInputSchema,
  independentSeriesInputSchema,
  rawSharedCategoryDataSchema,
  rawIndependentCategoryDataSchema,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import { type PieChartGroup, type DoughnutChartGroup } from "./types.ts";

const pieOptionsFields = {
  varyColors: z.boolean().optional(),
  explosion: roundedIntInRangeSchema({
    minimum: 0,
    maximum: maximumExplosionForCurrentValidationProfile,
    boundary: "rounded-result",
    errorCode: "invalid-chart-option",
    label: "explosion",
  }).optional(),
  firstSliceAngle: roundedIntInRangeSchema({
    minimum: 0,
    maximum: 360,
    boundary: "input-and-result",
    errorCode: "invalid-chart-option",
    label: "firstSliceAngle",
  }).optional(),
};

const PieChartGroupRawSchema = z
  .strictObject({
    kind: z.literal("pie"),
    data: rawSharedCategoryDataSchema,
    series: z.array(categorySeriesInputSchema).min(1).readonly(),
    ...pieOptionsFields,
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .readonly()
  .superRefine((group, ctx) => {
    validateCategoryGroupSeries(group, ctx);
  });

export const pieChartGroupSchema =
  PieChartGroupRawSchema as unknown as z.ZodType<PieChartGroup>;

const doughnutOptionsFields = {
  kind: z.literal("doughnut"),
  ...pieOptionsFields,
  holeSize: roundedIntInRangeSchema({
    minimum: 10,
    maximum: 90,
    boundary: "input-and-result",
    errorCode: "invalid-chart-option",
    label: "holeSize",
  }).optional(),
  dataLabels: z
    .union([z.literal(false), rawChartDataLabelsBaseSchema])
    .optional(),
};

const DoughnutSharedGroupRawSchema = z
  .strictObject({
    ...doughnutOptionsFields,
    data: rawSharedCategoryDataSchema,
    series: z.array(categorySeriesInputSchema).min(1).readonly(),
  })
  .readonly();

const DoughnutIndependentGroupRawSchema = z
  .strictObject({
    ...doughnutOptionsFields,
    data: rawIndependentCategoryDataSchema,
    series: z.array(independentSeriesInputSchema).min(1).readonly(),
  })
  .readonly();

const independentSchema = DoughnutIndependentGroupRawSchema.superRefine(
  validateCategoryGroupSeries,
);
const sharedSchema = DoughnutSharedGroupRawSchema.superRefine(
  validateCategoryGroupSeries,
);
export const doughnutChartGroupSchema = z.union([
  sharedSchema,
  independentSchema,
]) as unknown as z.ZodType<DoughnutChartGroup>;
export const pieDeclaration = {
  shape: PieChartGroupRawSchema.unwrap().shape,
  parse: (value: unknown) => pieChartGroupSchema.safeParse(value),
};
export const doughnutDeclaration = {
  shape: DoughnutSharedGroupRawSchema.unwrap().shape,
  parse: (value: Record<string, unknown>) =>
    (isPlainRecord(value["data"]) &&
    value["data"]["kind"] === "independent-categories"
      ? independentSchema
      : sharedSchema
    ).safeParse(value) as z.ZodSafeParseResult<DoughnutChartGroup>,
};
