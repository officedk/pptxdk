import { z } from "zod";

import { analysisLineSchema } from "../../analysis-lines.ts";
import {
  pointLabelTextSchema,
  rawChartPointObject,
  validateDataLabelSettingsForKind,
  addChartIssue,
  categorySeriesInputSchema,
  chartSeriesFormatFields,
  rawChartDataLabelsBaseSchema,
  rawSharedCategoryDataSchema,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import type { PieOfPieChartGroup, BarOfPieChartGroup } from "./types.ts";

const split = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("auto") }),
  z.strictObject({
    kind: z.literal("position"),
    count: z.int().min(0).max(32000),
  }),
  z.strictObject({ kind: z.literal("value"), threshold: z.number().finite() }),
  z.strictObject({
    kind: z.literal("percent"),
    threshold: z.number().min(0).max(100),
  }),
  z.strictObject({
    kind: z.literal("custom"),
    indices: z.array(z.int().nonnegative()).readonly(),
  }),
]);
const schema = z
  .strictObject({
    kind: z.enum(["pieOfPie", "barOfPie"]),
    data: rawSharedCategoryDataSchema,
    series: z.tuple([categorySeriesInputSchema]).readonly(),
    summarySlice: z
      .strictObject({
        label: pointLabelTextSchema,
        fill: rawChartPointObject.shape.color,
        border: z.union([rawChartPointObject.shape.line, z.literal("none")]),
        dataLabels: rawChartPointObject.shape.dataLabels,
      })
      .optional(),
    split: split.optional(),
    secondPlotSize: z.int().min(5).max(200).optional(),
    gapWidth: z.int().min(0).max(500).optional(),
    seriesLines: analysisLineSchema.optional(),
    varyColors: z.boolean().optional(),
    explosion: chartSeriesFormatFields.explosion,
    dataLabels: z
      .union([z.literal(false), rawChartDataLabelsBaseSchema])
      .optional(),
  })
  .superRefine((group, ctx) => {
    validateCategoryGroupSeries(group, ctx);
    validateDataLabelSettingsForKind(
      group.summarySlice?.dataLabels,
      group.kind,
      undefined,
      ctx,
      ["summarySlice", "dataLabels"],
      false,
    );
    if (group.split?.kind === "custom") {
      const seen = new Set<number>();
      for (const [offset, index] of group.split.indices.entries()) {
        if (index >= group.data.categories.length || seen.has(index))
          addChartIssue(
            ctx,
            "invalid-chart-option",
            "Custom split indices must identify distinct source points",
            ["split", "indices", offset],
          );
        seen.add(index);
      }
    }
  });
export const ofPieDeclaration = {
  shape: schema.shape,
  authorSchema: schema,
  parse: (value: unknown) =>
    schema.safeParse(value) as z.ZodSafeParseResult<
      PieOfPieChartGroup | BarOfPieChartGroup
    >,
};
