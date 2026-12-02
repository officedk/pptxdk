import { z } from "zod";
import { colorValueSchema } from "#/kernel/capability.ts";
import { rawChartDataLabelsBaseSchema, categorySeriesInputSchema, rawSharedCategoryDataSchema, rawChartCategoryAxisReferencesSchema, chartMarkerOptionSchema, rawChartPointObject, validateCategoryGroupSeries } from "../../chart-schema-fields.ts";
import type { RadarChartGroup } from "./types.ts";

const point = rawChartPointObject.omit({explosion:true,invertIfNegative:true});
const series = categorySeriesInputSchema.unwrap().omit({ smooth:true, trendlines:true,errorBars:true, explosion:true, invertIfNegative:true });
const common = {
 kind:z.literal("radar"),
 axes:rawChartCategoryAxisReferencesSchema.optional(),
 data:rawSharedCategoryDataSchema,
 dataLabels:z.union([z.literal(false),rawChartDataLabelsBaseSchema]).optional(),
 varyColors:z.boolean().optional(),
};
const filled = z.strictObject({...common,filled:z.literal(true),series:z.array(series.omit({marker:true}).extend({points:z.record(z.string(),point.omit({marker:true})).optional()})).min(1)});
const line = z.strictObject({...common,filled:z.literal(false).optional(),markers:z.boolean().optional(),series:z.array(series.extend({color:colorValueSchema.optional(),marker:chartMarkerOptionSchema.optional(),points:z.record(z.string(),point.extend({color:colorValueSchema.optional(),marker:chartMarkerOptionSchema.optional()})).optional()})).min(1)});
const schema = z.union([filled,line]).superRefine(validateCategoryGroupSeries) as z.ZodType<RadarChartGroup>;
export const radarDeclaration = {shape:line.shape,parse:(input:unknown)=>schema.safeParse(input)};
