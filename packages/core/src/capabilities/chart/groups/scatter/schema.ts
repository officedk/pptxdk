import { z } from "zod";

import {
  addChartIssue,
  scatterDataLabelsObjectSchema,
  scatterChartSeriesSchema,
  rawScatterDataSchema,
  rawChartXYAxisReferencesSchema,
  rawScatterLineSchema,
  validatePointIndexKeys,
  validateDataLabelSettingsForKind,
  validateErrorBarsForKind,
  validateTrendlinesForGroup,
} from "../../chart-schema-fields.ts";
import { type ScatterChartGroup } from "./types.ts";

const rawScatterChartGroupSchema = z
  .strictObject({
    varyColors: z.boolean().optional(),
    kind: z.literal("scatter"),
    data: rawScatterDataSchema,
    series: z.array(scatterChartSeriesSchema).min(1).readonly(),
    axes: rawChartXYAxisReferencesSchema.optional(),
    line: rawScatterLineSchema.optional(),
    markers: z.boolean().optional(),
    dataLabels: z
      .union([z.literal(false), scatterDataLabelsObjectSchema.readonly()])
      .optional(),
  })
  .readonly()
  .superRefine((group, ctx) => {
    const line = group.line;
    const markers = group.markers ?? true;
    const showLine = line !== undefined && line !== false;
    if (!showLine && !markers) {
      addChartIssue(
        ctx,
        "invalid-scatter-presentation",
        "scatter group must draw markers or a connecting line",
      );
    }
    validateDataLabelSettingsForKind(
      group.dataLabels,
      "scatter",
      undefined,
      ctx,
      ["dataLabels"],
      false,
    );
    for (const [seriesIndex, item] of group.series.entries()) {
      const seriesPath = ["series", seriesIndex] as const;
      if (item.x.length !== item.y.length) {
        addChartIssue(
          ctx,
          "invalid-data",
          `Series "${item.name}" has ${item.x.length} X and ${item.y.length} Y observations`,
          [...seriesPath],
        );
      }
      if (!showLine && item.line !== undefined) {
        addChartIssue(
          ctx,
          "invalid-line",
          `Series "${item.name}".line requires a connecting line on its scatter group`,
          [...seriesPath, "line"],
        );
      }
      if (!markers && item.marker !== undefined) {
        addChartIssue(
          ctx,
          "invalid-marker",
          `Series "${item.name}".marker requires the scatter group to enable markers`,
          [...seriesPath, "marker"],
        );
      }
      validateDataLabelSettingsForKind(
        item.dataLabels,
        "scatter",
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
          if (!showLine && point.line !== undefined) {
            addChartIssue(
              ctx,
              "invalid-line",
              "A point line requires a connecting line on its scatter group",
              [...seriesPath, "points", rawIndex, "line"],
            );
          }
          if (!markers && point.marker !== undefined) {
            addChartIssue(
              ctx,
              "invalid-marker",
              `Series "${item.name}" data point ${rawIndex}.marker requires the scatter group to enable markers`,
              [...seriesPath, "points", rawIndex, "marker"],
            );
          }
          validateDataLabelSettingsForKind(
            point.dataLabels,
            "scatter",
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
          "scatter",
          item.x.length,
          ctx,
          [...seriesPath, "errorBars", "x"],
        );
        validateErrorBarsForKind(
          item.errorBars.y,
          "scatter",
          item.y.length,
          ctx,
          [...seriesPath, "errorBars", "y"],
        );
      }
      validateTrendlinesForGroup(
        item.trendlines,
        "scatter",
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

const scatterChartGroupSchema: z.ZodType<ScatterChartGroup> =
  rawScatterChartGroupSchema as unknown as z.ZodType<ScatterChartGroup>;

export const scatterDeclaration = {
  shape: rawScatterChartGroupSchema.unwrap().shape,
  authorSchema: rawScatterChartGroupSchema,
  parse: (value: unknown) => scatterChartGroupSchema.safeParse(value),
};
