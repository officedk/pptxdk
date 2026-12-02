import { z } from "zod";

import { chartFillSchema, type ChartFill } from "./chart-fill.ts";
import { rawChartLineSchema, type ChartLine } from "./chart-schema-fields.ts";

/** Disallow category-series analysis options on other group families, including forwarded props. */
export type NoAnalysisLines = {
  readonly dropLines?: never;
  readonly hiLowLines?: never;
  readonly upDownBars?: never;
  readonly seriesLines?: never;
};
export type ChartAnalysisLine = boolean | ChartLine;
export const analysisLineSchema = z.union([z.boolean(), rawChartLineSchema]);

export type ChartUpDownBarStyle = {
  readonly fill?: ChartFill | undefined;
  readonly border?: ChartLine | "none" | undefined;
};
/** Up bars compare the last series with the first series at each category. */
export type ChartUpDownBars = {
  readonly gapWidth?: number | undefined;
  readonly up?: ChartUpDownBarStyle | undefined;
  readonly down?: ChartUpDownBarStyle | undefined;
};
const barStyle = z
  .strictObject({
    fill: chartFillSchema.optional(),
    border: z.union([rawChartLineSchema, z.literal("none")]).optional(),
  })
  .readonly();
export const upDownBarsSchema = z.union([
  z.boolean(),
  z
    .strictObject({
      gapWidth: z.number().int().min(0).max(500).optional(),
      up: barStyle.optional(),
      down: barStyle.optional(),
    })
    .readonly(),
]);
