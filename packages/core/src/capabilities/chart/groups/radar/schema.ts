import { z } from "zod";

import { colorValueSchema } from "#/kernel/capability.ts";

import {
  rawChartDataLabelsBaseSchema,
  categorySeriesInputSchema,
  rawSharedCategoryDataSchema,
  rawChartCategoryAxisReferencesSchema,
  chartMarkerOptionSchema,
  rawChartPointObject,
  validateCategoryGroupSeries,
} from "../../chart-schema-fields.ts";
import type { RadarChartGroup } from "./types.ts";

const point = rawChartPointObject.omit({
  explosion: true,
  invertIfNegative: true,
});
const series = categorySeriesInputSchema.unwrap().omit({
  smooth: true,
  trendlines: true,
  errorBars: true,
  explosion: true,
  invertIfNegative: true,
});
const common = {
  kind: z.literal("radar"),
  axes: rawChartCategoryAxisReferencesSchema.optional(),
  data: rawSharedCategoryDataSchema,
  dataLabels: z
    .union([z.literal(false), rawChartDataLabelsBaseSchema])
    .optional(),
  varyColors: z.boolean().optional(),
};
const filled = z.strictObject({
  ...common,
  filled: z.literal(true),
  series: z
    .array(
      series.omit({ marker: true }).extend({
        points: z.record(z.string(), point.omit({ marker: true })).optional(),
      }),
    )
    .min(1),
});
const line = z.strictObject({
  ...common,
  filled: z.literal(false).optional(),
  markers: z.boolean().optional(),
  series: z
    .array(
      series.extend({
        color: colorValueSchema.optional(),
        marker: chartMarkerOptionSchema.optional(),
        points: z
          .record(
            z.string(),
            point.extend({
              color: colorValueSchema.optional(),
              marker: chartMarkerOptionSchema.optional(),
            }),
          )
          .optional(),
      }),
    )
    .min(1),
});
const schema = z
  .union([filled, line])
  .superRefine(validateCategoryGroupSeries) as z.ZodType<RadarChartGroup>;
export const radarDeclaration = {
  shape: line.shape,
  authorSchema: schema,
  parse: (input: unknown) => schema.safeParse(input),
};

/** Rectangular placement fields may be present in native axis XML, but have no polar authoring meaning. */
export function polarChartIssue(
  groups: readonly { kind: string }[],
  axes: unknown,
) {
  if (!groups.some((group) => group.kind === "radar")) return undefined;
  if (groups.some((group) => group.kind !== "radar"))
    return {
      field: "groups",
      message:
        "Radar groups require a polar chart containing only radar groups",
    };
  if (!axes || typeof axes !== "object") return undefined;
  const entries = Object.entries(axes);
  if (entries.length !== 2)
    return {
      field: "axes",
      message: "Radar groups must share one category and value axis pair",
    };
  for (const [name, axis] of entries) {
    if (
      axis &&
      typeof axis === "object" &&
      ("position" in axis ||
        "crosses" in axis ||
        "crossesAt" in axis ||
        "crossBetween" in axis)
    )
      return {
        field: `axes.${name}`,
        message:
          "Polar axes do not support rectangular position or crossing options",
      };
  }
  return undefined;
}
