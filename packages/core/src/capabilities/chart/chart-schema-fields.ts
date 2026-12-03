import { isCircularKind } from "#chart/circular-kind.ts";

import {
  excelDateSerial,
  type IsoDateString,
  type ChartTimeUnit,
} from "./date-axis.ts";
export type { IsoDateString, ChartTimeUnit } from "./date-axis.ts";
import { z } from "zod";

import {
  colorValueSchema,
  layoutStyleShape,
  textStyleShape,
  type ColorValue,
  type LayoutStyle,
  type TextStyle,
} from "#/kernel/capability.ts";
import { pxToEmu, xmlEscape } from "#/kernel/pptx-write/xml.ts";

import {
  chartFillSchema,
  solidChartColor,
  type ChartFill,
} from "./chart-fill.ts";
import { chartDataLabelPositions } from "./chart-labels.ts";

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

const maximumLineWidthEmu = 20_116_800;
export const maximumShapeExtentEmu = 2_147_483_647;
export const maximumExplosionForCurrentValidationProfile = 2_147_483_647;

export function isPlainRecord(
  value: unknown,
): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isValidXml10String(value: string): boolean {
  try {
    xmlEscape(value);
    return true;
  } catch {
    return false;
  }
}

export function addChartIssue(
  ctx: z.RefinementCtx,
  errorCode: string,
  message: string,
  path: readonly (string | number)[] = [],
): void {
  ctx.addIssue({
    code: "custom",
    message,
    path: [...path],
    params: { errorCode },
  });
}

function nonEmptyStringSchema(errorCode: string, message: string) {
  return z.string().superRefine((value, ctx) => {
    if (value.trim() === "") {
      addChartIssue(ctx, errorCode, message);
    }
  });
}

export function nonEmptyXmlStringSchema(errorCode: string, label: string) {
  return z.string().superRefine((value, ctx) => {
    if (value.trim() === "") {
      addChartIssue(ctx, errorCode, `${label} must be a non-empty string`);
      return;
    }
    if (!isValidXml10String(value)) {
      addChartIssue(
        ctx,
        "invalid-xml-character",
        `${label} contains characters not allowed in XML 1.0`,
      );
    }
  });
}

export function xmlStringSchema(label: string) {
  return z.string().superRefine((value, ctx) => {
    if (!isValidXml10String(value)) {
      addChartIssue(
        ctx,
        "invalid-xml-character",
        `${label} contains characters not allowed in XML 1.0`,
      );
    }
  });
}

export function roundedIntInRangeSchema(options: {
  readonly minimum: number;
  readonly maximum: number;
  readonly boundary: "input-and-result" | "rounded-result";
  readonly errorCode: string;
  readonly label: string;
}) {
  return z
    .number()
    .finite()
    .superRefine((value, ctx) => {
      const rounded = Math.round(value);
      if (
        (options.boundary === "input-and-result" &&
          (value < options.minimum || value > options.maximum)) ||
        rounded < options.minimum ||
        rounded > options.maximum
      ) {
        addChartIssue(
          ctx,
          options.errorCode,
          options.boundary === "rounded-result"
            ? `${options.label} rounded value must be within range of ${options.minimum} to ${options.maximum}`
            : `${options.label} must be within format range of ${options.minimum} to ${options.maximum}`,
        );
      }
    })
    .transform((value) => Math.round(value));
}

export type ChartKind =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "pieOfPie"
  | "barOfPie"
  | "doughnut"
  | "stock"
  | "radar"
  | "scatter"
  | "bubble";
const rawChartKindSchema = z.enum([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "pieOfPie",
  "barOfPie",
  "doughnut",
  "stock",
  "radar",
  "scatter",
  "bubble",
]);
export const chartKindSchema: z.ZodType<ChartKind> =
  rawChartKindSchema satisfies z.ZodType<
    AssertExact<ChartKind, z.infer<typeof rawChartKindSchema>> extends true
      ? ChartKind
      : never
  >;

export type ChartTextStyle = Omit<TextStyle, "textWrap"> & {
  readonly rotation?: number | undefined;
};
const rawChartTextStyleObjectSchema = z
  .strictObject({
    ...textStyleShape,
    rotation: z.number().min(-90).max(90).optional(),
  })
  .omit({ textWrap: true });
export const rawChartTextStyleSchema = rawChartTextStyleObjectSchema.readonly();
export const chartTextStyleKeys: readonly string[] = Object.keys(
  rawChartTextStyleObjectSchema.shape,
);
export const chartTextStyleSchema: z.ZodType<ChartTextStyle> =
  rawChartTextStyleSchema satisfies z.ZodType<
    AssertExact<
      ChartTextStyle,
      z.infer<typeof rawChartTextStyleSchema>
    > extends true
      ? ChartTextStyle
      : never
  >;

export type ChartStyle = LayoutStyle & ChartTextStyle;
const rawChartStyleObjectSchema = z.strictObject({
  ...rawChartTextStyleObjectSchema.shape,
  ...layoutStyleShape,
});
export const rawChartStyleSchema = rawChartStyleObjectSchema.readonly();
export const chartStyleKeys: readonly string[] = Object.keys(
  rawChartStyleObjectSchema.shape,
);
export const chartStyleSchema: z.ZodType<ChartStyle> =
  rawChartStyleSchema satisfies z.ZodType<
    AssertExact<ChartStyle, z.infer<typeof rawChartStyleSchema>> extends true
      ? ChartStyle
      : never
  >;

export type ChartAxisTitle =
  | string
  | { readonly text: string; readonly style?: ChartTextStyle | undefined };
export const titleFields = {
  text: nonEmptyXmlStringSchema("invalid-parameter", "title.text"),
  style: rawChartTextStyleSchema.optional(),
};
const axisTitleSchema = z.union([
  nonEmptyXmlStringSchema("invalid-parameter", "title"),
  z.strictObject(titleFields).readonly(),
]);

export type ChartLineDash =
  | "solid"
  | "dash"
  | "dot"
  | "dashDot"
  | "longDash"
  | "longDashDot"
  | "longDashDotDot";
const rawChartLineDashSchema = z.enum([
  "solid",
  "dash",
  "dot",
  "dashDot",
  "longDash",
  "longDashDot",
  "longDashDotDot",
]);
export const chartLineDashSchema: z.ZodType<ChartLineDash> =
  rawChartLineDashSchema satisfies z.ZodType<
    AssertExact<
      ChartLineDash,
      z.infer<typeof rawChartLineDashSchema>
    > extends true
      ? ChartLineDash
      : never
  >;

export type ChartLine = {
  readonly color?: ColorValue | undefined;
  readonly width?: number | undefined;
  readonly dash?: ChartLineDash | undefined;
};
export const rawChartLineSchema = z
  .strictObject({
    color: colorValueSchema.optional(),
    width: z
      .number()
      .finite()
      .positive()
      .refine((value) => pxToEmu(value) <= maximumLineWidthEmu, {
        message: "width converted value exceeds writable line width range",
      })
      .optional(),
    dash: rawChartLineDashSchema.optional(),
  })
  .readonly();
export const chartLineSchema: z.ZodType<ChartLine> =
  rawChartLineSchema satisfies z.ZodType<
    AssertExact<ChartLine, z.infer<typeof rawChartLineSchema>> extends true
      ? ChartLine
      : never
  >;

export type ChartMarkerSymbol =
  | "auto"
  | "circle"
  | "dash"
  | "diamond"
  | "dot"
  | "none"
  | "plus"
  | "square"
  | "star"
  | "triangle"
  | "x";
const rawChartMarkerSymbolSchema = z.enum([
  "auto",
  "circle",
  "dash",
  "diamond",
  "dot",
  "none",
  "plus",
  "square",
  "star",
  "triangle",
  "x",
]);
export const chartMarkerSymbolSchema: z.ZodType<ChartMarkerSymbol> =
  rawChartMarkerSymbolSchema satisfies z.ZodType<
    AssertExact<
      ChartMarkerSymbol,
      z.infer<typeof rawChartMarkerSymbolSchema>
    > extends true
      ? ChartMarkerSymbol
      : never
  >;

export type ChartMarker = {
  readonly symbol?: ChartMarkerSymbol | undefined;
  readonly size?: number | undefined;
  readonly fill?: ChartFill | undefined;
  readonly line?: ChartLine | undefined;
};
const rawChartMarkerSchema = z
  .strictObject({
    symbol: rawChartMarkerSymbolSchema.optional(),
    size: z.number().int().min(2).max(72).optional(),
    fill: chartFillSchema.optional(),
    line: rawChartLineSchema.optional(),
  })
  .readonly();
export const chartMarkerSchema: z.ZodType<ChartMarker> =
  rawChartMarkerSchema satisfies z.ZodType<
    AssertExact<ChartMarker, z.infer<typeof rawChartMarkerSchema>> extends true
      ? ChartMarker
      : never
  >;

const rawChartMarkerOptionSchema = z.union([z.boolean(), rawChartMarkerSchema]);
export const chartMarkerOptionSchema: z.ZodType<boolean | ChartMarker> =
  rawChartMarkerOptionSchema;

export const chartPointValueSchema: z.ZodType<number | null> = z
  .number()
  .finite()
  .nullable();
const rawChartSeriesValuesSchema = z.array(chartPointValueSchema).readonly();
export const chartSeriesValuesSchema: z.ZodType<readonly (number | null)[]> =
  rawChartSeriesValuesSchema;
const rawChartCategoriesSchema = z
  .array(xmlStringSchema("category"))
  .readonly();
export const chartCategoriesSchema: z.ZodType<readonly string[]> =
  rawChartCategoriesSchema;

export type ChartDataLabelPosition =
  | "center"
  | "insideEnd"
  | "insideBase"
  | "outsideEnd"
  | "bestFit"
  | "left"
  | "right"
  | "bottom"
  | "top";
const rawChartDataLabelPositionSchema = z.enum([
  "center",
  "insideEnd",
  "insideBase",
  "outsideEnd",
  "bestFit",
  "left",
  "right",
  "bottom",
  "top",
]);
export const chartDataLabelPositionSchema: z.ZodType<ChartDataLabelPosition> =
  rawChartDataLabelPositionSchema satisfies z.ZodType<
    AssertExact<
      ChartDataLabelPosition,
      z.infer<typeof rawChartDataLabelPositionSchema>
    > extends true
      ? ChartDataLabelPosition
      : never
  >;

const separatorStringSchema = z
  .string()
  .min(1)
  .superRefine((value, ctx) => {
    if (!isValidXml10String(value)) {
      addChartIssue(
        ctx,
        "invalid-xml-character",
        "separator contains characters not allowed in XML 1.0",
      );
    }
  });

export const pointLabelTextSchema = xmlStringSchema("text")
  .superRefine((value, ctx) => {
    if (value.length === 0) {
      addChartIssue(
        ctx,
        "invalid-data-labels",
        "text must be a non-empty string",
      );
    }
  })
  .optional();

const dataLabelCommonFields = {
  value: z.boolean().optional(),
  percent: z.boolean().optional(),
  category: z.boolean().optional(),
  seriesName: z.boolean().optional(),
  xValue: z.boolean().optional(),
  separator: separatorStringSchema.optional(),
  numberFormat: nonEmptyXmlStringSchema(
    "invalid-data-labels",
    "numberFormat",
  ).optional(),
  leaderLines: z.union([z.boolean(), rawChartLineSchema]).optional(),
  style: rawChartTextStyleSchema.optional(),
};

const chartDataLabelsObjectSchema = z.strictObject({
  ...dataLabelCommonFields,
  position: rawChartDataLabelPositionSchema.optional(),
});

export const rawChartDataLabelsBaseSchema =
  chartDataLabelsObjectSchema.readonly();
export const chartDataLabelsBaseSchema: z.ZodType<ChartDataLabelSettings> =
  rawChartDataLabelsBaseSchema;

export type ChartDataLabels<
  Position extends ChartDataLabelPosition = ChartDataLabelPosition,
> = {
  readonly value?: boolean | undefined;
  readonly percent?: boolean | undefined;
  readonly category?: boolean | undefined;
  readonly seriesName?: boolean | undefined;
  readonly separator?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly leaderLines?: boolean | ChartLine | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly position?: Position | undefined;
};

export type ChartDataLabelOverride = {
  /** Custom label text replaces the automatic fields. Newlines start separate lines. */
  readonly text?: string | undefined;
  readonly value?: boolean | undefined;
  readonly percent?: boolean | undefined;
  readonly category?: boolean | undefined;
  readonly seriesName?: boolean | undefined;
  readonly separator?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly position?: ChartDataLabelPosition | undefined;
};
const rawChartDataLabelOverrideSchema = chartDataLabelsObjectSchema
  .omit({
    leaderLines: true,
    xValue: true,
  })
  .extend({ text: pointLabelTextSchema })
  .readonly();
export const chartDataLabelOverrideSchema: z.ZodType<ChartDataLabelOverride> =
  rawChartDataLabelOverrideSchema satisfies z.ZodType<
    AssertExact<
      ChartDataLabelOverride,
      z.infer<typeof rawChartDataLabelOverrideSchema>
    > extends true
      ? ChartDataLabelOverride
      : never
  >;

export type ChartSeriesDataLabelOverride = {
  readonly value?: boolean | undefined;
  readonly percent?: boolean | undefined;
  readonly category?: boolean | undefined;
  readonly seriesName?: boolean | undefined;
  readonly separator?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly leaderLines?: boolean | ChartLine | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly position?: ChartDataLabelPosition | undefined;
};
const rawChartSeriesDataLabelOverrideSchema = chartDataLabelsObjectSchema
  .omit({
    xValue: true,
  })
  .readonly();
export const chartSeriesDataLabelOverrideSchema: z.ZodType<ChartSeriesDataLabelOverride> =
  rawChartSeriesDataLabelOverrideSchema satisfies z.ZodType<
    AssertExact<
      ChartSeriesDataLabelOverride,
      z.infer<typeof rawChartSeriesDataLabelOverrideSchema>
    > extends true
      ? ChartSeriesDataLabelOverride
      : never
  >;

export type ChartDataLabelSettings = {
  readonly text?: string | undefined;
  readonly value?: boolean | undefined;
  readonly percent?: boolean | undefined;
  readonly category?: boolean | undefined;
  readonly seriesName?: boolean | undefined;
  readonly xValue?: boolean | undefined;
  readonly separator?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly leaderLines?: boolean | ChartLine | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly position?: ChartDataLabelPosition | undefined;
};
const rawChartDataLabelSettingsSchema = chartDataLabelsObjectSchema
  .extend({ text: pointLabelTextSchema })
  .readonly();
export const chartDataLabelSettingsSchema: z.ZodType<ChartDataLabelSettings> =
  rawChartDataLabelSettingsSchema satisfies z.ZodType<
    AssertExact<
      ChartDataLabelSettings,
      z.infer<typeof rawChartDataLabelSettingsSchema>
    > extends true
      ? ChartDataLabelSettings
      : never
  >;

export const scatterDataLabelsObjectSchema = z.strictObject({
  ...dataLabelCommonFields,
  position: z.enum(["left", "right", "bottom", "top", "center"]).optional(),
});

export type ScatterDataLabels = {
  readonly value?: boolean | undefined;
  readonly seriesName?: boolean | undefined;
  readonly xValue?: boolean | undefined;
  readonly separator?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly position?:
    | "left"
    | "right"
    | "bottom"
    | "top"
    | "center"
    | undefined;
};
const rawScatterDataLabelsBaseSchema = scatterDataLabelsObjectSchema
  .omit({ percent: true, category: true, leaderLines: true })
  .readonly();
export const scatterDataLabelsBaseSchema: z.ZodType<ScatterDataLabels> =
  rawScatterDataLabelsBaseSchema satisfies z.ZodType<
    AssertExact<
      ScatterDataLabels,
      z.infer<typeof rawScatterDataLabelsBaseSchema>
    > extends true
      ? ScatterDataLabels
      : never
  >;

export type ScatterDataLabelOverride = {
  /** Custom label text replaces the automatic fields. Newlines start separate lines. */
  readonly text?: string | undefined;
  readonly value?: boolean | undefined;
  readonly seriesName?: boolean | undefined;
  readonly xValue?: boolean | undefined;
  readonly separator?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly position?:
    | "left"
    | "right"
    | "bottom"
    | "top"
    | "center"
    | undefined;
};
const rawScatterDataLabelOverrideSchema = scatterDataLabelsObjectSchema
  .omit({
    percent: true,
    category: true,
    leaderLines: true,
  })
  .extend({ text: pointLabelTextSchema })
  .readonly();
export const scatterDataLabelOverrideSchema: z.ZodType<ScatterDataLabelOverride> =
  rawScatterDataLabelOverrideSchema satisfies z.ZodType<
    AssertExact<
      ScatterDataLabelOverride,
      z.infer<typeof rawScatterDataLabelOverrideSchema>
    > extends true
      ? ScatterDataLabelOverride
      : never
  >;

export const rawChartPointObject = z.strictObject({
  invertIfNegative: z.boolean().optional(),
  color: chartFillSchema.optional(),
  line: rawChartLineSchema.optional(),
  marker: z.unknown().optional(),
  explosion: roundedIntInRangeSchema({
    minimum: 0,
    maximum: maximumExplosionForCurrentValidationProfile,
    boundary: "rounded-result",
    errorCode: "invalid-chart-option",
    label: "explosion",
  }).optional(),
  dataLabels: z
    .union([z.literal(false), rawChartDataLabelOverrideSchema])
    .optional(),
});
const ChartPointRawSchema = rawChartPointObject.readonly();

export type ChartPoint = {
  readonly invertIfNegative?: boolean | undefined;
  readonly color?: ChartFill | undefined;
  readonly line?: ChartLine | undefined;
  readonly explosion?: number | undefined;
  readonly marker?: boolean | ChartMarker | undefined;
  readonly dataLabels?: false | ChartDataLabelOverride | undefined;
};
export const chartPointSchema: z.ZodType<ChartPoint> =
  ChartPointRawSchema as unknown as z.ZodType<
    AssertExact<
      Omit<ChartPoint, "marker">,
      Omit<z.infer<typeof ChartPointRawSchema>, "marker">
    > extends true
      ? ChartPoint
      : never
  >;

export type ScatterChartPoint = {
  readonly color?: ColorValue | undefined;
  readonly line?: ChartLine | undefined;
  readonly marker?: boolean | ChartMarker | undefined;
  readonly dataLabels?: false | ScatterDataLabelOverride | undefined;
};
const rawScatterChartPointSchema = z
  .strictObject({
    color: colorValueSchema.optional(),
    line: rawChartLineSchema.optional(),
    marker: rawChartMarkerOptionSchema.optional(),
    dataLabels: z
      .union([z.literal(false), rawScatterDataLabelOverrideSchema])
      .optional(),
  })
  .readonly();
export const scatterChartPointSchema: z.ZodType<ScatterChartPoint> =
  rawScatterChartPointSchema satisfies z.ZodType<
    AssertExact<
      ScatterChartPoint,
      z.infer<typeof rawScatterChartPointSchema>
    > extends true
      ? ScatterChartPoint
      : never
  >;

export type ChartTrendlineType =
  | "linear"
  | "exponential"
  | "logarithmic"
  | "polynomial"
  | "power"
  | "movingAverage";
const rawChartTrendlineTypeSchema = z.enum([
  "linear",
  "exponential",
  "logarithmic",
  "polynomial",
  "power",
  "movingAverage",
]);
export const chartTrendlineTypeSchema: z.ZodType<ChartTrendlineType> =
  rawChartTrendlineTypeSchema satisfies z.ZodType<
    AssertExact<
      ChartTrendlineType,
      z.infer<typeof rawChartTrendlineTypeSchema>
    > extends true
      ? ChartTrendlineType
      : never
  >;

type ChartTrendlineLabel = {
  readonly text?: string | undefined;
  readonly numberFormat?: string | undefined;
  readonly style?: ChartTextStyle | undefined;
};

const trendlineBaseFields = {
  name: z.string().min(1).optional(),
  label: z
    .strictObject({
      text: z.string().min(1).optional(),
      numberFormat: z.string().min(1).optional(),
      style: rawChartTextStyleSchema.optional(),
    })
    .readonly()
    .optional(),
  line: rawChartLineSchema.optional(),
  forward: z.number().finite().positive().optional(),
  backward: z.number().finite().positive().optional(),
};

const trendlineDisplayFields = {
  displayEquation: z.boolean().optional(),
  displayRSquared: z.boolean().optional(),
};

export type ChartTrendline = {
  /** Editable legend entry for this trendline. */
  readonly name?: string | undefined;
  /** Custom text replaces the automatic equation and R-squared annotation. */
  readonly label?: ChartTrendlineLabel | undefined;
} & (
  | {
      readonly line?: ChartLine | undefined;
      readonly forward?: number | undefined;
      readonly backward?: number | undefined;
      readonly displayEquation?: boolean | undefined;
      readonly displayRSquared?: boolean | undefined;
      readonly type: "linear" | "exponential";
      readonly intercept?: number | undefined;
      readonly order?: undefined;
      readonly period?: undefined;
    }
  | {
      readonly line?: ChartLine | undefined;
      readonly forward?: number | undefined;
      readonly backward?: number | undefined;
      readonly displayEquation?: boolean | undefined;
      readonly displayRSquared?: boolean | undefined;
      readonly type: "logarithmic" | "power";
      readonly intercept?: undefined;
      readonly order?: undefined;
      readonly period?: undefined;
    }
  | {
      readonly line?: ChartLine | undefined;
      readonly forward?: number | undefined;
      readonly backward?: number | undefined;
      readonly displayEquation?: boolean | undefined;
      readonly displayRSquared?: boolean | undefined;
      readonly type: "polynomial";
      readonly order: number;
      readonly intercept?: number | undefined;
      readonly period?: undefined;
    }
  | {
      readonly line?: ChartLine | undefined;
      readonly forward?: number | undefined;
      readonly backward?: number | undefined;
      readonly type: "movingAverage";
      readonly period: number;
      readonly intercept?: undefined;
      readonly order?: undefined;
      readonly displayEquation?: undefined;
      readonly displayRSquared?: undefined;
    }
);
const rawChartTrendlineSchema = z.discriminatedUnion("type", [
  z
    .strictObject({
      ...trendlineBaseFields,
      ...trendlineDisplayFields,
      type: z.literal("linear"),
      intercept: z.number().finite().optional(),
      order: z.never().optional(),
      period: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...trendlineBaseFields,
      ...trendlineDisplayFields,
      type: z.literal("exponential"),
      intercept: z.number().finite().optional(),
      order: z.never().optional(),
      period: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...trendlineBaseFields,
      ...trendlineDisplayFields,
      type: z.literal("logarithmic"),
      intercept: z.never().optional(),
      order: z.never().optional(),
      period: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...trendlineBaseFields,
      ...trendlineDisplayFields,
      type: z.literal("polynomial"),
      order: z.number().int().min(2).max(6),
      intercept: z.number().finite().optional(),
      period: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...trendlineBaseFields,
      ...trendlineDisplayFields,
      type: z.literal("power"),
      intercept: z.never().optional(),
      order: z.never().optional(),
      period: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...trendlineBaseFields,
      type: z.literal("movingAverage"),
      period: z.number().int().min(2).max(255),
      intercept: z.never().optional(),
      order: z.never().optional(),
      displayEquation: z.never().optional(),
      displayRSquared: z.never().optional(),
    })
    .readonly(),
]);
export const chartTrendlineSchema: z.ZodType<ChartTrendline> =
  rawChartTrendlineSchema satisfies z.ZodType<
    AssertExact<
      ChartTrendline,
      z.infer<typeof rawChartTrendlineSchema>
    > extends true
      ? ChartTrendline
      : never
  >;

export type ChartErrorBarValues = readonly (number | null)[];
const rawChartErrorBarValuesSchema = z
  .array(z.number().finite().nonnegative().nullable())
  .readonly();
export const chartErrorBarValuesSchema: z.ZodType<ChartErrorBarValues> =
  rawChartErrorBarValuesSchema satisfies z.ZodType<
    AssertExact<
      ChartErrorBarValues,
      z.infer<typeof rawChartErrorBarValuesSchema>
    > extends true
      ? ChartErrorBarValues
      : never
  >;

export type ChartErrorBarInclude = "both" | "plus" | "minus";
const rawChartErrorBarIncludeSchema = z.enum(["both", "plus", "minus"]);
export const chartErrorBarIncludeSchema: z.ZodType<ChartErrorBarInclude> =
  rawChartErrorBarIncludeSchema satisfies z.ZodType<
    AssertExact<
      ChartErrorBarInclude,
      z.infer<typeof rawChartErrorBarIncludeSchema>
    > extends true
      ? ChartErrorBarInclude
      : never
  >;

const errorBarStyleFields = {
  endCap: z.boolean().optional(),
  line: rawChartLineSchema.optional(),
};

export type ChartCustomErrorBars =
  | {
      readonly endCap?: boolean | undefined;
      readonly line?: ChartLine | undefined;
      readonly type: "custom";
      readonly include?: "both" | undefined;
      readonly plus: ChartErrorBarValues;
      readonly minus: ChartErrorBarValues;
      readonly value?: undefined;
    }
  | {
      readonly endCap?: boolean | undefined;
      readonly line?: ChartLine | undefined;
      readonly type: "custom";
      readonly include: "plus";
      readonly plus: ChartErrorBarValues;
      readonly minus?: undefined;
      readonly value?: undefined;
    }
  | {
      readonly endCap?: boolean | undefined;
      readonly line?: ChartLine | undefined;
      readonly type: "custom";
      readonly include: "minus";
      readonly minus: ChartErrorBarValues;
      readonly plus?: undefined;
      readonly value?: undefined;
    };
const rawChartCustomErrorBarsSchema = z.discriminatedUnion("include", [
  z
    .strictObject({
      ...errorBarStyleFields,
      type: z.literal("custom"),
      include: z.literal("both").optional(),
      plus: rawChartErrorBarValuesSchema,
      minus: rawChartErrorBarValuesSchema,
      value: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...errorBarStyleFields,
      type: z.literal("custom"),
      include: z.literal("plus"),
      plus: rawChartErrorBarValuesSchema,
      minus: z.never().optional(),
      value: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...errorBarStyleFields,
      type: z.literal("custom"),
      include: z.literal("minus"),
      minus: rawChartErrorBarValuesSchema,
      plus: z.never().optional(),
      value: z.never().optional(),
    })
    .readonly(),
]);
export const chartCustomErrorBarsSchema: z.ZodType<ChartCustomErrorBars> =
  rawChartCustomErrorBarsSchema satisfies z.ZodType<
    AssertExact<
      ChartCustomErrorBars,
      z.infer<typeof rawChartCustomErrorBarsSchema>
    > extends true
      ? ChartCustomErrorBars
      : never
  >;

export type ChartErrorBars =
  | {
      readonly endCap?: boolean | undefined;
      readonly line?: ChartLine | undefined;
      readonly include?: ChartErrorBarInclude | undefined;
      readonly type: "fixed" | "percentage" | "standardDeviation";
      readonly value: number;
      readonly plus?: undefined;
      readonly minus?: undefined;
    }
  | {
      readonly endCap?: boolean | undefined;
      readonly line?: ChartLine | undefined;
      readonly include?: ChartErrorBarInclude | undefined;
      readonly type: "standardError";
      readonly value?: undefined;
      readonly plus?: undefined;
      readonly minus?: undefined;
    }
  | ChartCustomErrorBars;
const rawChartErrorBarsSchema = z.discriminatedUnion("type", [
  z
    .strictObject({
      ...errorBarStyleFields,
      include: rawChartErrorBarIncludeSchema.optional(),
      type: z.enum(["fixed", "percentage", "standardDeviation"]),
      value: z.number().finite().nonnegative(),
      plus: z.never().optional(),
      minus: z.never().optional(),
    })
    .readonly(),
  z
    .strictObject({
      ...errorBarStyleFields,
      include: rawChartErrorBarIncludeSchema.optional(),
      type: z.literal("standardError"),
      value: z.never().optional(),
      plus: z.never().optional(),
      minus: z.never().optional(),
    })
    .readonly(),
  rawChartCustomErrorBarsSchema,
]);
export const chartErrorBarsSchema: z.ZodType<ChartErrorBars> =
  rawChartErrorBarsSchema satisfies z.ZodType<
    AssertExact<
      ChartErrorBars,
      z.infer<typeof rawChartErrorBarsSchema>
    > extends true
      ? ChartErrorBars
      : never
  >;

export type ScatterErrorBars = {
  readonly x?: ChartErrorBars | undefined;
  readonly y?: ChartErrorBars | undefined;
};
const rawScatterErrorBarsSchema = z
  .strictObject({
    x: rawChartErrorBarsSchema.optional(),
    y: rawChartErrorBarsSchema.optional(),
  })
  .readonly()
  .superRefine((value, ctx) => {
    if (value.x === undefined && value.y === undefined) {
      addChartIssue(
        ctx,
        "invalid-error-bars",
        "errorBars must declare x, y, or both",
      );
    }
  });
export const scatterErrorBarsSchema: z.ZodType<ScatterErrorBars> =
  rawScatterErrorBarsSchema satisfies z.ZodType<
    AssertExact<
      ScatterErrorBars,
      z.infer<typeof rawScatterErrorBarsSchema>
    > extends true
      ? ScatterErrorBars
      : never
  >;

export const chartSeriesFormatFields = {
  invertIfNegative: z.boolean().optional(),
  name: nonEmptyStringSchema(
    "invalid-data",
    "Series.name must be a non-empty string",
  ),
  color: chartFillSchema.optional(),
  line: rawChartLineSchema.optional(),
  explosion: roundedIntInRangeSchema({
    minimum: 0,
    maximum: maximumExplosionForCurrentValidationProfile,
    boundary: "rounded-result",
    errorCode: "invalid-chart-option",
    label: "explosion",
  }).optional(),
  dataLabels: z
    .union([z.literal(false), chartDataLabelsObjectSchema.readonly()])
    .optional(),
  marker: z.unknown().optional(),
  points: z.record(z.string(), chartPointSchema).readonly().optional(),
  trendlines: z.array(rawChartTrendlineSchema).readonly().optional(),
};

export const categorySeriesInputSchema = z
  .strictObject({
    ...chartSeriesFormatFields,
    values: rawChartSeriesValuesSchema,
    smooth: z.boolean().optional(),
    errorBars: rawChartErrorBarsSchema.optional(),
  })
  .readonly();

/** The common editable data and formatting every category series can carry. */
export type CategorySeriesBase<Point> = {
  readonly name: string;
  readonly values: readonly (number | null)[];
  readonly color?: ChartFill | undefined;
  readonly line?: ChartLine | undefined;
  readonly dataLabels?: false | ChartSeriesDataLabelOverride | undefined;
  readonly points?: Readonly<Record<number, Point>> | undefined;
};

export const independentSeriesInputSchema = z
  .strictObject({
    ...chartSeriesFormatFields,
    categories: rawChartCategoriesSchema,
    values: rawChartSeriesValuesSchema,
    smooth: z.boolean().optional(),
    errorBars: rawChartErrorBarsSchema.optional(),
  })
  .readonly();

const ScatterChartSeriesRawSchema = z
  .strictObject({
    name: nonEmptyStringSchema(
      "invalid-data",
      "Series.name must be a non-empty string",
    ),
    x: rawChartSeriesValuesSchema,
    y: rawChartSeriesValuesSchema,
    color: colorValueSchema.optional(),
    line: rawChartLineSchema.optional(),
    dataLabels: z
      .union([z.literal(false), rawScatterDataLabelsBaseSchema])
      .optional(),
    marker: rawChartMarkerOptionSchema.optional(),
    points: z
      .record(z.string(), rawScatterChartPointSchema)
      .readonly()
      .optional(),
    trendlines: z.array(rawChartTrendlineSchema).readonly().optional(),
    errorBars: rawScatterErrorBarsSchema.optional(),
  })
  .readonly();

export type ScatterChartSeries = {
  readonly name: string;
  readonly x: readonly (number | null)[];
  readonly y: readonly (number | null)[];
  readonly color?: ColorValue | undefined;
  readonly line?: ChartLine | undefined;
  readonly dataLabels?: false | ScatterDataLabels | undefined;
  readonly marker?: boolean | ChartMarker | undefined;
  readonly points?: Readonly<Record<number, ScatterChartPoint>> | undefined;
  readonly trendlines?: readonly ChartTrendline[] | undefined;
  readonly errorBars?: ScatterErrorBars | undefined;
};

export const scatterChartSeriesSchema: z.ZodType<ScatterChartSeries> =
  ScatterChartSeriesRawSchema;

export type SharedCategoryData = {
  readonly kind: "shared-categories";
  readonly categories: readonly string[];
};
export const rawSharedCategoryDataSchema = z
  .strictObject({
    kind: z.literal("shared-categories"),
    categories: rawChartCategoriesSchema,
  })
  .readonly();
export const sharedCategoryDataSchema: z.ZodType<SharedCategoryData> =
  rawSharedCategoryDataSchema satisfies z.ZodType<
    AssertExact<
      SharedCategoryData,
      z.infer<typeof rawSharedCategoryDataSchema>
    > extends true
      ? SharedCategoryData
      : never
  >;
export type DateCategoryData = {
  readonly kind: "date-categories";
  readonly dates: readonly IsoDateString[];
};
const isoDateSchema = z.custom<IsoDateString>(
  (value) =>
    typeof value === "string" && Number.isFinite(excelDateSerial(value)),
  { error: "Expected a real ISO calendar date in the Excel 1900 date system" },
);
export const rawCartesianCategoryDataSchema = z.discriminatedUnion("kind", [
  rawSharedCategoryDataSchema,
  z
    .strictObject({
      kind: z.literal("date-categories"),
      dates: z.array(isoDateSchema).readonly(),
    })
    .readonly(),
]);
export type ChartGroupData = SharedCategoryData | DateCategoryData;

export type IndependentCategoryData = {
  readonly kind: "independent-categories";
};
export const rawIndependentCategoryDataSchema = z
  .strictObject({
    kind: z.literal("independent-categories"),
  })
  .readonly();
export const independentCategoryDataSchema: z.ZodType<IndependentCategoryData> =
  rawIndependentCategoryDataSchema satisfies z.ZodType<
    AssertExact<
      IndependentCategoryData,
      z.infer<typeof rawIndependentCategoryDataSchema>
    > extends true
      ? IndependentCategoryData
      : never
  >;

export type ScatterData = {
  readonly kind: "xy";
};
export const rawScatterDataSchema = z
  .strictObject({
    kind: z.literal("xy"),
  })
  .readonly();
export const scatterDataSchema: z.ZodType<ScatterData> =
  rawScatterDataSchema satisfies z.ZodType<
    AssertExact<ScatterData, z.infer<typeof rawScatterDataSchema>> extends true
      ? ScatterData
      : never
  >;

export type ChartTickMark = "none" | "in" | "out" | "cross";
const rawChartTickMarkSchema = z.enum(["none", "in", "out", "cross"]);
export const chartTickMarkSchema: z.ZodType<ChartTickMark> =
  rawChartTickMarkSchema satisfies z.ZodType<
    AssertExact<
      ChartTickMark,
      z.infer<typeof rawChartTickMarkSchema>
    > extends true
      ? ChartTickMark
      : never
  >;

export type ChartTickLabelPosition = "nextTo" | "high" | "low" | "none";
const rawChartTickLabelPositionSchema = z.enum([
  "nextTo",
  "high",
  "low",
  "none",
]);
export const chartTickLabelPositionSchema: z.ZodType<ChartTickLabelPosition> =
  rawChartTickLabelPositionSchema satisfies z.ZodType<
    AssertExact<
      ChartTickLabelPosition,
      z.infer<typeof rawChartTickLabelPositionSchema>
    > extends true
      ? ChartTickLabelPosition
      : never
  >;

export type ChartAxisCrossing = "autoZero" | "max" | "min";
const rawChartAxisCrossingSchema = z.enum(["autoZero", "max", "min"]);
export const chartAxisCrossingSchema: z.ZodType<ChartAxisCrossing> =
  rawChartAxisCrossingSchema satisfies z.ZodType<
    AssertExact<
      ChartAxisCrossing,
      z.infer<typeof rawChartAxisCrossingSchema>
    > extends true
      ? ChartAxisCrossing
      : never
  >;

export type ChartAxisPosition = "bottom" | "top" | "left" | "right";
const rawChartAxisPositionSchema = z.enum(["bottom", "top", "left", "right"]);
export const chartAxisPositionSchema: z.ZodType<ChartAxisPosition> =
  rawChartAxisPositionSchema satisfies z.ZodType<
    AssertExact<
      ChartAxisPosition,
      z.infer<typeof rawChartAxisPositionSchema>
    > extends true
      ? ChartAxisPosition
      : never
  >;

export type ChartDisplayBlanksAs = "gap" | "zero" | "span";
export const rawChartDisplayBlanksAsSchema = z.enum(["gap", "zero", "span"]);
export const chartDisplayBlanksAsSchema: z.ZodType<ChartDisplayBlanksAs> =
  rawChartDisplayBlanksAsSchema satisfies z.ZodType<
    AssertExact<
      ChartDisplayBlanksAs,
      z.infer<typeof rawChartDisplayBlanksAsSchema>
    > extends true
      ? ChartDisplayBlanksAs
      : never
  >;

const axisBaseFields = {
  visible: z.boolean().optional(),
  gridlines: z.union([z.boolean(), rawChartLineSchema]).optional(),
  minorGridlines: z.union([z.boolean(), rawChartLineSchema]).optional(),
  line: z.union([z.boolean(), rawChartLineSchema]).optional(),
  style: rawChartTextStyleSchema.optional(),
  title: axisTitleSchema.optional(),
  majorTickMark: rawChartTickMarkSchema.optional(),
  minorTickMark: rawChartTickMarkSchema.optional(),
  tickLabelPosition: rawChartTickLabelPositionSchema.optional(),
  reversed: z.boolean().optional(),
  position: rawChartAxisPositionSchema.optional(),
  crosses: rawChartAxisCrossingSchema.optional(),
  crossesAt: z.number().finite().optional(),
};

type Crossing =
  | {
      readonly crosses?: ChartAxisCrossing | undefined;
      readonly crossesAt?: never;
    }
  | { readonly crosses?: never; readonly crossesAt: number };

type AxisCommon = {
  readonly visible?: boolean | undefined;
  readonly gridlines?: boolean | ChartLine | undefined;
  readonly minorGridlines?: boolean | ChartLine | undefined;
  readonly line?: boolean | ChartLine | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly title?: ChartAxisTitle | undefined;
  readonly majorTickMark?: ChartTickMark | undefined;
  readonly minorTickMark?: ChartTickMark | undefined;
  readonly tickLabelPosition?: ChartTickLabelPosition | undefined;
  readonly reversed?: boolean | undefined;
  readonly position?: ChartAxisPosition | undefined;
};
export type ChartCategoryAxis = Crossing &
  AxisCommon & {
    readonly kind: "category";
    readonly tickLabelSkip?: number | undefined;
    readonly tickMarkSkip?: number | undefined;
    readonly labelOffset?: number | undefined;
  };
const rawChartCategoryAxisSchema = z
  .strictObject({
    kind: z.literal("category"),
    ...axisBaseFields,
    tickLabelSkip: z.int().min(1).max(2147483647).optional(),
    tickMarkSkip: z.int().min(1).max(2147483647).optional(),
    labelOffset: z.int().min(0).max(1000).optional(),
  })
  .readonly()
  .superRefine((value, ctx) => {
    if (value.crosses !== undefined && value.crossesAt !== undefined) {
      addChartIssue(
        ctx,
        "invalid-axis",
        "axis must declare crosses or crossesAt, not both",
      );
    }
    if (
      value.crossesAt !== undefined &&
      (!Number.isSafeInteger(value.crossesAt) || value.crossesAt < 1)
    ) {
      addChartIssue(
        ctx,
        "invalid-axis",
        "crossesAt must be a positive integer category position",
        ["crossesAt"],
      );
    }
  });
export const chartCategoryAxisSchema =
  rawChartCategoryAxisSchema as unknown as z.ZodType<ChartCategoryAxis>;

export const displayUnitFactors = {
  hundreds: 100,
  thousands: 1000,
  tenThousands: 10000,
  hundredThousands: 100000,
  millions: 1000000,
  tenMillions: 10000000,
  hundredMillions: 100000000,
  billions: 1000000000,
  trillions: 1e12,
} as const;
export type ChartDisplayUnit = keyof typeof displayUnitFactors;
export type ChartDisplayUnits =
  | ChartDisplayUnit
  | { readonly unit: ChartDisplayUnit; readonly title?: string | undefined };
const unitSchema = z.enum(
  Object.keys(displayUnitFactors) as ChartDisplayUnit[],
);

export type ChartValueAxis = Crossing & {
  readonly displayUnits?: ChartDisplayUnits | undefined;
  readonly crossBetween?: "between" | "midCategory" | undefined;
  readonly kind: "value";
  readonly visible?: boolean | undefined;
  readonly gridlines?: boolean | ChartLine | undefined;
  readonly minorGridlines?: boolean | ChartLine | undefined;
  readonly line?: boolean | ChartLine | undefined;
  readonly style?: ChartTextStyle | undefined;
  readonly title?: ChartAxisTitle | undefined;
  readonly majorTickMark?: ChartTickMark | undefined;
  readonly minorTickMark?: ChartTickMark | undefined;
  readonly tickLabelPosition?: ChartTickLabelPosition | undefined;
  readonly reversed?: boolean | undefined;
  readonly position?: ChartAxisPosition | undefined;
  readonly min?: number | undefined;
  readonly max?: number | undefined;
  readonly majorUnit?: number | undefined;
  readonly minorUnit?: number | undefined;
  readonly numberFormat?: string | undefined;
  readonly logBase?: number | undefined;
};
export const rawChartValueAxisSchema = z
  .strictObject({
    kind: z.literal("value"),
    ...axisBaseFields,
    displayUnits: z
      .union([
        unitSchema,
        z.strictObject({
          unit: unitSchema,
          title: nonEmptyXmlStringSchema(
            "invalid-axis",
            "displayUnits.title",
          ).optional(),
        }),
      ])
      .optional(),
    crossBetween: z.enum(["between", "midCategory"]).optional(),
    min: z.number().finite().optional(),
    max: z.number().finite().optional(),
    majorUnit: z.number().finite().positive().optional(),
    minorUnit: z.number().finite().positive().optional(),
    numberFormat: nonEmptyXmlStringSchema(
      "invalid-axis",
      "numberFormat",
    ).optional(),
    logBase: z.number().finite().min(2).max(1000).optional(),
  })
  .readonly()
  .superRefine((value, ctx) => {
    if (
      value.min !== undefined &&
      value.max !== undefined &&
      value.min >= value.max
    ) {
      addChartIssue(ctx, "invalid-axis", "min must be less than max", ["min"]);
    }
    if (value.logBase !== undefined) {
      if (value.min !== undefined && value.min <= 0) {
        addChartIssue(
          ctx,
          "invalid-axis",
          "min must be greater than 0 for a logarithmic axis",
          ["min"],
        );
      }
      if (value.max !== undefined && value.max <= 0) {
        addChartIssue(
          ctx,
          "invalid-axis",
          "max must be greater than 0 for a logarithmic axis",
          ["max"],
        );
      }
      if (value.crossesAt !== undefined && value.crossesAt <= 0) {
        addChartIssue(
          ctx,
          "invalid-axis",
          "crossesAt must be greater than 0 for a logarithmic axis",
          ["crossesAt"],
        );
      }
    }
    if (value.crosses !== undefined && value.crossesAt !== undefined) {
      addChartIssue(
        ctx,
        "invalid-axis",
        "axis must declare crosses or crossesAt, not both",
      );
    }
  });
export const chartValueAxisSchema =
  rawChartValueAxisSchema as unknown as z.ZodType<ChartValueAxis>;

const timeUnitSchema = z.enum(["days", "months", "years"]);
export type ChartDateAxis = Crossing &
  AxisCommon & {
    readonly kind: "date";
    readonly min?: IsoDateString | undefined;
    readonly max?: IsoDateString | undefined;
    readonly numberFormat?: string | undefined;
    readonly baseUnit?: ChartTimeUnit | undefined;
    readonly majorUnit?: number | undefined;
    readonly minorUnit?: number | undefined;
    readonly majorTimeUnit?: ChartTimeUnit | undefined;
    readonly minorTimeUnit?: ChartTimeUnit | undefined;
  };
const rawChartDateAxisSchema = z
  .strictObject({
    ...axisBaseFields,
    kind: z.literal("date"),
    min: isoDateSchema.optional(),
    max: isoDateSchema.optional(),
    numberFormat: nonEmptyXmlStringSchema(
      "invalid-axis",
      "numberFormat",
    ).optional(),
    baseUnit: timeUnitSchema.optional(),
    majorUnit: z.number().finite().positive().optional(),
    minorUnit: z.number().finite().positive().optional(),
    majorTimeUnit: timeUnitSchema.optional(),
    minorTimeUnit: timeUnitSchema.optional(),
  })
  .readonly()
  .superRefine((axis, ctx) => {
    if (axis.crosses !== undefined && axis.crossesAt !== undefined)
      addChartIssue(ctx, "invalid-axis", "Choose one crossing");
    if (
      axis.min !== undefined &&
      axis.max !== undefined &&
      axis.min >= axis.max
    )
      addChartIssue(ctx, "invalid-axis", "min must be less than max", ["min"]);
  });
export const chartDateAxisSchema: z.ZodType<ChartDateAxis> =
  rawChartDateAxisSchema as unknown as z.ZodType<ChartDateAxis>;
export type ChartAxis = ChartCategoryAxis | ChartValueAxis | ChartDateAxis;
const rawChartAxisSchema = z.discriminatedUnion("kind", [
  rawChartCategoryAxisSchema,
  rawChartDateAxisSchema,
  rawChartValueAxisSchema,
]);
export const chartAxisSchema =
  rawChartAxisSchema as unknown as z.ZodType<ChartAxis>;

export type ChartAxes = Readonly<Record<string, ChartAxis>>;
const rawChartAxesSchema = z
  .record(z.string(), rawChartAxisSchema)
  .readonly()
  .superRefine((axes, ctx) => {
    const names = Object.keys(axes);
    if (names.length === 0) {
      addChartIssue(
        ctx,
        "invalid-axis",
        "Chart.axes must define at least one axis",
      );
    }
    for (const name of names) {
      if (name.trim() === "") {
        addChartIssue(
          ctx,
          "invalid-axis",
          "Chart.axes names must be non-empty strings",
          [name],
        );
      }
    }
  });
export const chartAxesSchema =
  rawChartAxesSchema as unknown as z.ZodType<ChartAxes>;

export type ChartCategoryAxisReferences = {
  readonly category: string;
  readonly value: string;
};
export const rawChartCategoryAxisReferencesSchema = z
  .strictObject({
    category: nonEmptyStringSchema(
      "invalid-chart-axes",
      "category axis reference must be non-empty",
    ),
    value: nonEmptyStringSchema(
      "invalid-chart-axes",
      "value axis reference must be non-empty",
    ),
  })
  .readonly();
export const chartCategoryAxisReferencesSchema: z.ZodType<ChartCategoryAxisReferences> =
  rawChartCategoryAxisReferencesSchema satisfies z.ZodType<
    AssertExact<
      ChartCategoryAxisReferences,
      z.infer<typeof rawChartCategoryAxisReferencesSchema>
    > extends true
      ? ChartCategoryAxisReferences
      : never
  >;

export type ChartXYAxisReferences = {
  readonly x: string;
  readonly y: string;
};
export const rawChartXYAxisReferencesSchema = z
  .strictObject({
    x: nonEmptyStringSchema(
      "invalid-chart-axes",
      "X axis reference must be non-empty",
    ),
    y: nonEmptyStringSchema(
      "invalid-chart-axes",
      "Y axis reference must be non-empty",
    ),
  })
  .readonly()
  .superRefine((value, ctx) => {
    if (value.x === value.y) {
      addChartIssue(
        ctx,
        "invalid-chart-axes",
        "axes must reference two distinct X and Y value axes",
      );
    }
  });
export const chartXYAxisReferencesSchema: z.ZodType<ChartXYAxisReferences> =
  rawChartXYAxisReferencesSchema satisfies z.ZodType<
    AssertExact<
      ChartXYAxisReferences,
      z.infer<typeof rawChartXYAxisReferencesSchema>
    > extends true
      ? ChartXYAxisReferences
      : never
  >;

export type ChartAxisReferences =
  | ChartCategoryAxisReferences
  | ChartXYAxisReferences;
const rawChartAxisReferencesSchema = z.union([
  rawChartCategoryAxisReferencesSchema,
  rawChartXYAxisReferencesSchema,
]);
export const chartAxisReferencesSchema: z.ZodType<ChartAxisReferences> =
  rawChartAxisReferencesSchema satisfies z.ZodType<
    AssertExact<
      ChartAxisReferences,
      z.infer<typeof rawChartAxisReferencesSchema>
    > extends true
      ? ChartAxisReferences
      : never
  >;

export type ScatterLine = false | "straight" | "smooth";
export const rawScatterLineSchema = z.union([
  z.literal(false),
  z.literal("straight"),
  z.literal("smooth"),
]);
export const scatterLineSchema: z.ZodType<ScatterLine> =
  rawScatterLineSchema satisfies z.ZodType<
    AssertExact<ScatterLine, z.infer<typeof rawScatterLineSchema>> extends true
      ? ScatterLine
      : never
  >;

export function validatePointIndexKeys(
  points: Readonly<Record<string, unknown>> | undefined,
  pointCount: number,
  seriesName: string,
  ctx: z.RefinementCtx,
  pathPrefix: readonly (string | number)[],
): void {
  if (points === undefined) return;
  for (const rawIndex of Object.keys(points)) {
    const pointIndex = Number(rawIndex);
    if (
      !/^\d+$/u.test(rawIndex) ||
      !Number.isSafeInteger(pointIndex) ||
      pointIndex < 0 ||
      pointIndex >= pointCount
    ) {
      addChartIssue(
        ctx,
        "invalid-data",
        `Series "${seriesName}" contains out-of-bounds data point index ${rawIndex}`,
        [...pathPrefix, "points", rawIndex],
      );
    }
  }
}

const pointDataLabelPositions = [
  "left",
  "right",
  "bottom",
  "top",
  "center",
] as const satisfies readonly ChartDataLabelPosition[];

const circularDataLabelPositions = [
  "center",
  "insideEnd",
  "outsideEnd",
  "bestFit",
] as const satisfies readonly ChartDataLabelPosition[];

const barUnstackedDataLabelPositions = [
  "center",
  "insideEnd",
  "insideBase",
  "outsideEnd",
] as const satisfies readonly ChartDataLabelPosition[];

const barStackedDataLabelPositions = [
  "center",
  "insideEnd",
  "insideBase",
] as const satisfies readonly ChartDataLabelPosition[];

export type ChartStacking = "stacked" | "percent";

/** Returns the Office-allowed `dLblPos` values for a chart kind and optional stacking mode. */
export function allowedDataLabelPositionsForKind(
  kind: ChartKind,
  stacking?: ChartStacking,
): readonly ChartDataLabelPosition[] {
  switch (kind) {
    case "area":
    case "radar":
    case "doughnut":
      return [];
    case "line":
    case "stock":
    case "scatter":
    case "bubble":
      return pointDataLabelPositions;
    case "pie":
    case "pieOfPie":
    case "barOfPie":
      return circularDataLabelPositions;
    case "column":
    case "bar":
      return stacking === undefined
        ? barUnstackedDataLabelPositions
        : barStackedDataLabelPositions;
  }
  const exhaustive: never = kind;
  return exhaustive;
}

export function validateDataLabelSettingsForKind(
  labels: false | ChartDataLabelSettings | undefined,
  kind: ChartKind,
  stacking: ChartStacking | undefined,
  ctx: z.RefinementCtx,
  path: readonly (string | number)[],
  allowLeaderLines: boolean,
): void {
  if (labels === undefined || labels === false) return;
  if (!allowLeaderLines && labels.leaderLines !== undefined) {
    addChartIssue(
      ctx,
      "unknown-parameter",
      "dataLabels contains unimplemented parameter leaderLines",
      [...path, "leaderLines"],
    );
  }
  if (labels.xValue !== undefined && kind !== "scatter" && kind !== "bubble") {
    addChartIssue(ctx, "invalid-data-labels", "xValue requires an XY chart", [
      ...path,
      "xValue",
    ]);
  }
  if (labels.percent === true && !isCircularKind(kind)) {
    addChartIssue(
      ctx,
      "invalid-data-labels",
      "percent is only supported for pie and doughnut charts",
      [...path, "percent"],
    );
  }
  if ((kind === "scatter" || kind === "bubble") && labels.category === true) {
    addChartIssue(
      ctx,
      "invalid-data-labels",
      "category is not applicable to scatter charts; X values are not category labels",
      [...path, "category"],
    );
  }
  if (labels.leaderLines !== undefined && !isCircularKind(kind)) {
    addChartIssue(
      ctx,
      "invalid-data-labels",
      "leaderLines is only supported for pie and doughnut charts",
      [...path, "leaderLines"],
    );
  }
  const position = labels.position;
  if (position === undefined) return;
  if (allowedDataLabelPositionsForKind(kind, stacking).includes(position)) {
    return;
  }
  const mapped = chartDataLabelPositions[position];
  switch (kind) {
    case "area":
    case "radar":
    case "doughnut":
      addChartIssue(
        ctx,
        "invalid-data-labels",
        `Office does not allow dLblPos for ${kind}Chart series data labels`,
        [...path, "position"],
      );
      return;
    case "scatter":
    case "bubble":
    case "line":
    case "stock":
      addChartIssue(
        ctx,
        "invalid-data-labels",
        `Office does not allow dLblPos="${mapped}" for ${kind}Chart series data labels`,
        [...path, "position"],
      );
      return;
    case "pie":
    case "pieOfPie":
    case "barOfPie":
      addChartIssue(
        ctx,
        "invalid-data-labels",
        `Office does not allow dLblPos="${mapped}" for pieChart series data labels`,
        [...path, "position"],
      );
      return;
    case "column":
    case "bar":
      addChartIssue(
        ctx,
        "invalid-data-labels",
        stacking !== undefined && position === "outsideEnd"
          ? 'Office does not allow dLblPos="outEnd" for stacked barChart series data labels'
          : `Office does not allow dLblPos="${mapped}" for barChart series data labels`,
        [...path, "position"],
      );
      return;
  }
}

export function validateErrorBarsForKind(
  bars: ChartErrorBars | undefined,
  kind: ChartKind,
  pointCount: number,
  ctx: z.RefinementCtx,
  path: readonly (string | number)[],
): void {
  if (bars === undefined) return;
  if (isCircularKind(kind)) {
    addChartIssue(
      ctx,
      "invalid-error-bars",
      `${kind} charts do not support native error bars`,
      path,
    );
    return;
  }
  if (bars.type === "custom") {
    if (bars.plus !== undefined && bars.plus.length !== pointCount) {
      addChartIssue(
        ctx,
        "invalid-error-bars",
        `plus must contain one magnitude per original series slot (${pointCount})`,
        [...path, "plus"],
      );
    }
    if (bars.minus !== undefined && bars.minus.length !== pointCount) {
      addChartIssue(
        ctx,
        "invalid-error-bars",
        `minus must contain one magnitude per original series slot (${pointCount})`,
        [...path, "minus"],
      );
    }
  }
}

export function validateTrendlinesForGroup(
  trendlines: readonly ChartTrendline[] | undefined,
  kind: ChartKind,
  stacking: "stacked" | "percent" | undefined,
  pointCount: number,
  fitPoints: readonly { readonly x: number; readonly y: number }[],
  ctx: z.RefinementCtx,
  path: readonly (string | number)[],
): void {
  if (trendlines === undefined) return;
  if (isCircularKind(kind)) {
    addChartIssue(
      ctx,
      "invalid-trendline",
      `${kind} charts do not support native trendlines`,
      path,
    );
    return;
  }
  if (stacking !== undefined) {
    addChartIssue(
      ctx,
      "invalid-trendline",
      `${kind} trendlines are not supported on stacked or percent-stacked groups`,
      path,
    );
    return;
  }
  for (const [index, item] of trendlines.entries()) {
    const itemPath = [...path, index];
    if (kind !== "scatter" && kind !== "bubble") {
      for (const side of ["forward", "backward"] as const) {
        const forecast = item[side];
        if (
          forecast !== undefined &&
          Math.abs(forecast * 2 - Math.round(forecast * 2)) > 1e-9
        ) {
          addChartIssue(
            ctx,
            "invalid-trendline",
            `${side} must be a multiple of 0.5 for category charts`,
            [...itemPath, side],
          );
        }
      }
    }
    if (item.type === "movingAverage" && item.period >= pointCount) {
      addChartIssue(
        ctx,
        "invalid-trendline",
        `period must be less than the series point count ${pointCount}`,
        [...itemPath, "period"],
      );
    }
    if (item.type === "logarithmic" && fitPoints.some(({ x }) => x <= 0)) {
      addChartIssue(
        ctx,
        "invalid-trendline-domain",
        "type logarithmic requires positive X values (category positions or scatter X)",
        [...itemPath, "type"],
      );
    }
    if (item.type === "exponential" && fitPoints.some(({ y }) => y <= 0)) {
      addChartIssue(
        ctx,
        "invalid-trendline-domain",
        "type exponential requires positive Y values",
        [...itemPath, "type"],
      );
    }
    if (
      item.type === "power" &&
      fitPoints.some(({ x, y }) => x <= 0 || y <= 0)
    ) {
      addChartIssue(
        ctx,
        "invalid-trendline-domain",
        "type power requires positive X and Y values",
        [...itemPath, "type"],
      );
    }
  }
}

export function validateCategoryGroupSeries(
  group: {
    readonly kind: Exclude<ChartKind, "scatter" | "bubble">;
    readonly data: ChartGroupData | IndependentCategoryData;
    readonly series: readonly z.infer<typeof categorySeriesInputSchema>[];
    readonly stacking?: "stacked" | "percent" | undefined;
    readonly dataLabels?: false | ChartDataLabelSettings | undefined;
  },
  ctx: z.RefinementCtx,
): void {
  const { kind, data, series, stacking } = group;
  validateDataLabelSettingsForKind(
    group.dataLabels,
    kind,
    stacking,
    ctx,
    ["dataLabels"],
    true,
  );
  if (kind === "pie" && series.length !== 1) {
    addChartIssue(
      ctx,
      "invalid-data",
      "pie chart currently only supports a single data series",
      ["series"],
    );
  }
  for (const [seriesIndex, item] of series.entries()) {
    const seriesPath = ["series", seriesIndex] as const;
    const categories =
      data.kind === "shared-categories"
        ? data.categories
        : data.kind === "date-categories"
          ? data.dates
          : (item as z.infer<typeof independentSeriesInputSchema>).categories;
    if (
      kind === "line" &&
      item.color !== undefined &&
      solidChartColor(item.color) === undefined
    )
      addChartIssue(ctx, "invalid-data", "Line series colors must be solid", [
        ...seriesPath,
        "color",
      ]);
    if (item.values.length !== categories.length) {
      addChartIssue(
        ctx,
        "invalid-data",
        `Series "${item.name}" has ${item.values.length} values for ${categories.length} categories`,
        [...seriesPath, "values"],
      );
    }
    if (isCircularKind(kind)) {
      for (const [valueIndex, value] of item.values.entries()) {
        if (value !== null && value < 0) {
          addChartIssue(
            ctx,
            "invalid-data",
            `Series "${item.name}" pie value ${valueIndex + 1} cannot be negative`,
            [...seriesPath, "values", valueIndex],
          );
        }
      }
    }
    if (item.explosion !== undefined && !isCircularKind(kind)) {
      addChartIssue(
        ctx,
        "invalid-chart-option",
        `Series "${item.name}" explosion is only supported for pie and doughnut charts`,
        [...seriesPath, "explosion"],
      );
    }
    if (item.marker !== undefined) {
      if (kind !== "line" && kind !== "radar" && kind !== "stock") {
        addChartIssue(
          ctx,
          "invalid-marker",
          `Series "${item.name}".marker is only applicable to line and scatter chart series and points`,
          [...seriesPath, "marker"],
        );
      } else {
        const parsedMarker = chartMarkerOptionSchema.safeParse(item.marker);
        if (!parsedMarker.success) {
          for (const issue of parsedMarker.error.issues) {
            ctx.addIssue({
              ...issue,
              path: [...seriesPath, "marker", ...issue.path],
            });
          }
        }
      }
    }
    if (
      item.invertIfNegative !== undefined &&
      kind !== "bar" &&
      kind !== "column"
    )
      addChartIssue(
        ctx,
        "invalid-chart-option",
        "invertIfNegative requires a bar or column series",
        [...seriesPath, "invertIfNegative"],
      );
    if (item.smooth !== undefined && kind !== "line") {
      addChartIssue(
        ctx,
        "invalid-smooth",
        `Series "${item.name}".smooth is only applicable to line chart series`,
        [...seriesPath, "smooth"],
      );
    }
    validateDataLabelSettingsForKind(
      item.dataLabels,
      kind,
      stacking,
      ctx,
      [...seriesPath, "dataLabels"],
      true,
    );
    validatePointIndexKeys(
      item.points,
      categories.length,
      item.name,
      ctx,
      seriesPath,
    );
    if (item.points !== undefined) {
      for (const [rawIndex, point] of Object.entries(item.points)) {
        if (
          point.invertIfNegative !== undefined &&
          kind !== "bar" &&
          kind !== "column"
        )
          addChartIssue(
            ctx,
            "invalid-chart-option",
            "invertIfNegative requires a bar or column point",
            [...seriesPath, "points", rawIndex, "invertIfNegative"],
          );
        if (
          kind === "line" &&
          point.color !== undefined &&
          solidChartColor(point.color) === undefined
        )
          addChartIssue(
            ctx,
            "invalid-data",
            "Line point colors must be solid",
            [...seriesPath, "points", rawIndex, "color"],
          );
        if (kind === "area" && point.color !== undefined) {
          addChartIssue(
            ctx,
            "invalid-data",
            "Area chart data points do not support individual fill colors; set the series color instead.",
            [...seriesPath, "points", rawIndex, "color"],
          );
        }
        if (point.marker !== undefined) {
          if (kind !== "line" && kind !== "radar" && kind !== "stock") {
            addChartIssue(
              ctx,
              "invalid-marker",
              `Series "${item.name}" data point ${rawIndex}.marker is only applicable to line and scatter chart series and points`,
              [...seriesPath, "points", rawIndex, "marker"],
            );
          } else {
            const parsedMarker = chartMarkerOptionSchema.safeParse(
              point.marker,
            );
            if (!parsedMarker.success) {
              for (const issue of parsedMarker.error.issues) {
                ctx.addIssue({
                  ...issue,
                  path: [
                    ...seriesPath,
                    "points",
                    rawIndex,
                    "marker",
                    ...issue.path,
                  ],
                });
              }
            }
          }
        }
        if (point.explosion !== undefined && !isCircularKind(kind)) {
          addChartIssue(
            ctx,
            "invalid-chart-option",
            `Series "${item.name}" data point ${rawIndex} explosion is only supported for pie and doughnut charts`,
            [...seriesPath, "points", rawIndex, "explosion"],
          );
        }
        validateDataLabelSettingsForKind(
          point.dataLabels,
          kind,
          stacking,
          ctx,
          [...seriesPath, "points", rawIndex, "dataLabels"],
          false,
        );
      }
    }
    validateErrorBarsForKind(item.errorBars, kind, categories.length, ctx, [
      ...seriesPath,
      "errorBars",
    ]);
    validateTrendlinesForGroup(
      item.trendlines,
      kind,
      stacking,
      categories.length,
      item.values.flatMap((value, pointIndex) =>
        value === null ? [] : [{ x: pointIndex + 1, y: value }],
      ),
      ctx,
      [...seriesPath, "trendlines"],
    );
  }
}
