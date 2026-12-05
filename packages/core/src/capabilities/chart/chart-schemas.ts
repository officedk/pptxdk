import { z } from "zod";

import {
  morphKeySchema,
  type MorphKey,
} from "#/capabilities/shared/morph-api.ts";
import {
  motionPropsShape,
  type MotionProps,
} from "#/capabilities/shared/motion-schemas.ts";
import {
  CapabilityError,
  zodIssueField,
  authorIdSchema,
  colorMapSchema,
  linkTargetSchema,
  themeOverrideSchema,
  type AuthorId,
  type ColorMap,
  type LinkTarget,
  type ThemeOverride,
} from "#/kernel/capability.ts";
import { pxToEmu } from "#/kernel/pptx-write/xml.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import { chartFillSchema, type ChartFill } from "./chart-fill.ts";
import {
  maximumShapeExtentEmu,
  isPlainRecord,
  addChartIssue,
  nonEmptyXmlStringSchema,
  xmlStringSchema,
  type ChartKind,
  chartKindSchema,
  type ChartTextStyle,
  rawChartTextStyleSchema,
  type ChartStyle,
  rawChartStyleSchema,
  type ChartAxisTitle,
  titleFields,
  type ChartLine,
  rawChartLineSchema,
  type ChartDisplayBlanksAs,
  rawChartDisplayBlanksAsSchema,
  chartDisplayBlanksAsSchema,
  type DateCategoryData,
  type SharedCategoryData,
  chartDateAxisSchema,
  chartCategoryAxisSchema,
  rawChartValueAxisSchema,
  chartValueAxisSchema,
  type ChartAxis,
  type ChartAxes,
  chartAxesSchema,
} from "./chart-schema-fields.ts";
import { barColumnDeclaration } from "./groups/bar-column/schema.ts";
import { type ColumnOrBarChartGroup } from "./groups/bar-column/types.ts";
import { bubbleDeclaration } from "./groups/bubble/schema.ts";
import type { BubbleChartGroup } from "./groups/bubble/types.ts";
import { lineDeclaration, areaDeclaration } from "./groups/line-area/schema.ts";
import { type LineOrAreaChartGroup } from "./groups/line-area/types.ts";
import { ofPieDeclaration } from "./groups/of-pie/schema.ts";
import type {
  PieOfPieChartGroup,
  BarOfPieChartGroup,
} from "./groups/of-pie/types.ts";
import {
  pieDeclaration,
  doughnutDeclaration,
} from "./groups/pie-doughnut/schema.ts";
import {
  type PieChartGroup,
  type DoughnutChartGroup,
} from "./groups/pie-doughnut/types.ts";
import { radarDeclaration, polarChartIssue } from "./groups/radar/schema.ts";
import type {
  RadarChartGroup,
  PolarCategoryAxis,
  PolarValueAxis,
} from "./groups/radar/types.ts";
import { scatterDeclaration } from "./groups/scatter/schema.ts";
import { type ScatterChartGroup } from "./groups/scatter/types.ts";
import { stockDeclaration } from "./groups/stock/schema.ts";
import type { StockChartGroup } from "./groups/stock/types.ts";
export type { StockChartGroup, StockSeries } from "./groups/stock/types.ts";

export type {
  PieOfPieChartGroup,
  BarOfPieChartGroup,
  OfPieSplit,
  OfPieSummarySlice,
} from "./groups/of-pie/types.ts";
export type ChartGroup =
  | PieOfPieChartGroup
  | BarOfPieChartGroup
  | StockChartGroup
  | ColumnOrBarChartGroup
  | LineOrAreaChartGroup
  | PieChartGroup
  | DoughnutChartGroup
  | RadarChartGroup
  | BubbleChartGroup
  | ScatterChartGroup;

const declarations = {
  column: barColumnDeclaration,
  bar: barColumnDeclaration,
  line: lineDeclaration,
  area: areaDeclaration,
  pie: pieDeclaration,
  pieOfPie: ofPieDeclaration,
  barOfPie: ofPieDeclaration,
  doughnut: doughnutDeclaration,
  stock: stockDeclaration,
  radar: radarDeclaration,
  bubble: bubbleDeclaration,
  scatter: scatterDeclaration,
} satisfies Record<
  ChartKind,
  {
    readonly shape: Readonly<Record<string, unknown>>;
    readonly authorSchema: z.ZodType;
    readonly parse: (
      value: Record<string, unknown>,
    ) => z.ZodSafeParseResult<ChartGroup>;
  }
>;
const knownGroupKeys = new Set(
  Object.values(declarations).flatMap(({ shape }) => Object.keys(shape)),
);

/** Distinct author schemas behind every concrete chart group variant. */
export const chartGroupAuthorSchemas: readonly z.ZodType[] = Object.freeze([
  ...new Set(
    Object.values(declarations).map(({ authorSchema }) => authorSchema),
  ),
]);

// Select the precise subform first so an invalid field retains its path in the original group.
export const chartGroupSchema: z.ZodType<ChartGroup> = z
  .looseObject({ kind: chartKindSchema })
  .transform((value, ctx) => {
    const result = declarations[value.kind].parse(value);
    if (result.success) return result.data;
    for (const issue of result.error.issues) ctx.addIssue({ ...issue });
    return z.NEVER;
  });

/** Pixel coordinates relative to the chart box's top-left corner. */
export type ChartManualRect = {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
};
const manualRectShape = {
  left: z.number().finite().nonnegative(),
  top: z.number().finite().nonnegative(),
  width: z.number().finite().positive(),
  height: z.number().finite().positive(),
};
type ChartFrameStyle = {
  readonly fill?: ChartFill | undefined;
  readonly border?: ChartLine | "none" | undefined;
};
const frameStyleShape = {
  fill: chartFillSchema.optional(),
  border: z.union([rawChartLineSchema, z.literal("none")]).optional(),
};
/** The editable table below a vertical category or date chart. */
export type ChartDataTable = {
  readonly showHorzBorder?: boolean | undefined;
  readonly showVertBorder?: boolean | undefined;
  readonly showOutline?: boolean | undefined;
  readonly showKeys?: boolean | undefined;
  readonly line?: ChartLine | undefined;
  readonly style?: ChartTextStyle | undefined;
};
export const chartDataTableSchema: z.ZodType<boolean | ChartDataTable> =
  z.union([
    z.boolean(),
    z
      .strictObject({
        showHorzBorder: z.boolean().optional(),
        showVertBorder: z.boolean().optional(),
        showOutline: z.boolean().optional(),
        showKeys: z.boolean().optional(),
        line: rawChartLineSchema.optional(),
        style: rawChartTextStyleSchema.optional(),
      })
      .readonly(),
  ]);

type DataTableKind = "column" | "line" | "area" | "stock";
export function supportsDataTable<G extends { kind: ChartKind }>(
  groups: readonly G[],
): groups is readonly (G & { kind: DataTableKind })[] {
  return groups.every(
    ({ kind }) =>
      kind === "column" ||
      kind === "line" ||
      kind === "area" ||
      kind === "stock",
  );
}

export type ChartPlotArea = ChartFrameStyle & {
  /** Omit the layout to retain the automatic plot margins. */
  readonly layout?: ChartManualRect | undefined;
};
const rawChartPlotAreaSchema = z
  .strictObject({
    ...frameStyleShape,
    layout: z.strictObject(manualRectShape).readonly().optional(),
  })
  .readonly();
export const chartPlotAreaSchema: z.ZodType<ChartPlotArea> =
  rawChartPlotAreaSchema;

/** Title and legend positions may leave either dimension to native text measurement. */
export type ChartFrameLayout = Pick<ChartManualRect, "left" | "top"> & {
  readonly width?: number | undefined;
  readonly height?: number | undefined;
};
export type ChartFloatingFrame = ChartFrameStyle & {
  /** Whether the title or legend overlaps the plot area. Defaults to false. */
  readonly overlay?: boolean | undefined;
  readonly layout?: ChartFrameLayout | undefined;
};
const floatingFrameShape = {
  ...frameStyleShape,
  overlay: z.boolean().optional(),
  layout: z
    .strictObject(manualRectShape)
    .partial({ width: true, height: true })
    .readonly()
    .optional(),
};
export type ChartTitle =
  | string
  | (Exclude<ChartAxisTitle, string> & ChartFloatingFrame);
const rawChartTitleSchema = z.union([
  nonEmptyXmlStringSchema("invalid-parameter", "title"),
  z.strictObject({ ...titleFields, ...floatingFrameShape }).readonly(),
]);
export const chartTitleSchema: z.ZodType<ChartTitle> = rawChartTitleSchema;

export type ChartLegendPosition =
  | "top"
  | "bottom"
  | "left"
  | "right"
  | "topRight";
const legendPositionSchema = z.enum([
  "top",
  "bottom",
  "left",
  "right",
  "topRight",
]);
/**
 * Each native legend entry selects either c:delete or c:txPr, so the flat object stays spreadable
 * while the combinations OOXML cannot express are rejected at runtime.
 */
export type ChartLegendEntryConfig = {
  readonly hidden?: boolean | undefined;
  readonly style?: ChartTextStyle | undefined;
};
const legendEntrySchema = z
  .strictObject({
    hidden: z.boolean().optional(),
    style: rawChartTextStyleSchema.optional(),
  })
  .readonly()
  .superRefine((entry, ctx) => {
    if (entry.hidden === true && entry.style !== undefined) {
      addChartIssue(
        ctx,
        "invalid-legend",
        "Legend entry cannot combine hidden: true with style because native c:delete and c:txPr are mutually exclusive",
      );
    }
    if (entry.hidden === undefined && entry.style === undefined) {
      addChartIssue(
        ctx,
        "invalid-legend",
        "Legend entry requires hidden or style",
      );
    }
  });
export type ChartLegendConfig = ChartFloatingFrame & {
  /** Docking position. Defaults to the right edge. */
  readonly position?: ChartLegendPosition | undefined;
  readonly style?: ChartTextStyle | undefined;
  /** Overrides by zero-based native legend index, before hidden entries are removed. */
  readonly entries?:
    | Readonly<Record<number, ChartLegendEntryConfig>>
    | undefined;
};
export type ChartLegend = false | ChartLegendPosition | ChartLegendConfig;
const rawChartLegendSchema = z.union([
  z.literal(false),
  legendPositionSchema,
  z
    .strictObject({
      ...floatingFrameShape,
      position: legendPositionSchema.optional(),
      style: rawChartTextStyleSchema.optional(),
      entries: z
        .record(
          z
            .string()
            .regex(/^(?:0|[1-9]\d*)$/u)
            .refine((key) => Number(key) <= 0xffffffff),
          legendEntrySchema,
        )
        .readonly()
        .optional(),
    })
    .readonly(),
]);
export const chartLegendSchema: z.ZodType<ChartLegend> = rawChartLegendSchema;

export const chartCoordinateSchema = z
  .number()
  .finite()
  .min(-1_000_000)
  .max(1_000_000);

export const chartExtentSchema = z
  .number()
  .finite()
  .positive()
  .superRefine((value, ctx) => {
    const emu = pxToEmu(value);
    if (emu < 1 || emu > maximumShapeExtentEmu) {
      addChartIssue(
        ctx,
        "invalid-coordinate",
        `converted value must be within closed interval of 1 to ${maximumShapeExtentEmu} EMU`,
      );
    }
  });

type ChartAppearance = MotionProps & {
  readonly id?: AuthorId | undefined;
  /** Selection pane name. Supply either this name or `morphKey` because both write the same OOXML `<p:cNvPr name>` attribute. */
  readonly name?: string | undefined;
  readonly placeholder?: string | undefined;
  /** Cross-slide handle. Its `!!`-prefixed label occupies the OOXML `<p:cNvPr name>` attribute, so omit the explicit `name`. */
  readonly morphKey?: MorphKey | undefined;
  readonly link?: LinkTarget | undefined;
  /** Overrides native theme colors, fonts, and formatting for this chart part. */
  readonly themeOverride?: ThemeOverride | undefined;
  /** Maps all twelve scheme color slots within this chart's effective theme. */
  readonly colorMapOverride?: ColorMap | undefined;
  readonly title?: ChartTitle | undefined;
  readonly legend?: ChartLegend | undefined;
  /** Plot frame decoration and optional manual layout in pixels relative to the chart box's top-left corner. */
  readonly plotArea?: ChartPlotArea | undefined;
  readonly style?: ChartStyle | undefined;
};
type AxisNames<
  Axes extends ChartAxes,
  Role extends ChartAxis["kind"],
> = Extract<
  {
    [Key in keyof Axes]: Extract<Axes[Key], { kind: Role }> extends never
      ? never
      : Key;
  }[keyof Axes],
  string
>;

type DefaultCategoryReferences = {
  readonly category: "category";
  readonly value: "value";
};
type DefaultXYReferences = { readonly x: "x"; readonly y: "y" };

type CategoryReferences<
  Axes extends ChartAxes | undefined,
  Role extends "category" | "date" = "category",
> = Axes extends ChartAxes
  ? {
      readonly category: AxisNames<Axes, Role>;
      readonly value: AxisNames<Axes, "value">;
    }
  : DefaultCategoryReferences;

type DistinctXYReferences<Names extends string> = {
  [X in Names]: { readonly x: X; readonly y: Exclude<Names, X> };
}[Names];
type XYReferences<Axes extends ChartAxes | undefined> = Axes extends ChartAxes
  ? string extends AxisNames<Axes, "value">
    ? { readonly x: string; readonly y: string }
    : DistinctXYReferences<AxisNames<Axes, "value">>
  : DefaultXYReferences;

// References may be omitted only when the declarations are the default pair
// for this coordinate system. A string index signature leaves that decision to resolve.
type GroupReferences<Axes, References, Defaults> = Axes extends ChartAxes
  ? string extends keyof Axes
    ? { readonly axes?: References | undefined }
    : [Exclude<keyof Axes, keyof Defaults>, Defaults] extends [
          never,
          References,
        ]
      ? { readonly axes?: References | undefined }
      : { readonly axes: References }
  : { readonly axes?: References | undefined };

type CartesianGroup<Axes extends ChartAxes | undefined> = ChartAxes extends Axes
  ?
      | ColumnOrBarChartGroup
      | StockChartGroup
      | LineOrAreaChartGroup
      | ScatterChartGroup
      | BubbleChartGroup
  :
      | ((ColumnOrBarChartGroup | LineOrAreaChartGroup | StockChartGroup) & {
          readonly data: SharedCategoryData;
        } & GroupReferences<
            Axes,
            CategoryReferences<Axes>,
            DefaultCategoryReferences
          >)
      | (Axes extends ChartAxes
          ? (ColumnOrBarChartGroup | LineOrAreaChartGroup | StockChartGroup) & {
              readonly data: DateCategoryData;
              readonly axes: CategoryReferences<Axes, "date">;
            }
          : never)
      | ((ScatterChartGroup | BubbleChartGroup) &
          GroupReferences<Axes, XYReferences<Axes>, DefaultXYReferences>);

type PolarGroup<Axes extends ChartAxes | undefined> = RadarChartGroup &
  GroupReferences<Axes, CategoryReferences<Axes>, DefaultCategoryReferences>;
type AxislessGroup =
  | PieChartGroup
  | DoughnutChartGroup
  | PieOfPieChartGroup
  | BarOfPieChartGroup;
type ChartCoordinates<Axes extends ChartAxes | undefined> =
  | {
      readonly axes?: Axes | undefined;
      readonly groups: readonly (CartesianGroup<Axes> & {
        kind: DataTableKind;
      })[];
      readonly dataTable?: boolean | ChartDataTable | undefined;
      readonly displayBlanksAs?: ChartDisplayBlanksAs | undefined;
    }
  | {
      readonly axes?:
        | (Axes & Readonly<Record<string, PolarCategoryAxis | PolarValueAxis>>)
        | undefined;
      readonly groups: readonly [PolarGroup<Axes>, ...PolarGroup<Axes>[]];
      readonly dataTable?: never;
      readonly displayBlanksAs?: "gap" | "zero" | undefined;
    }
  | {
      readonly axes?: never;
      readonly dataTable?: never;
      readonly groups:
        | readonly [AxislessGroup | CartesianGroup<Axes> | PolarGroup<Axes>]
        | readonly [PolarGroup<Axes>, ...PolarGroup<Axes>[]]
        | readonly CartesianGroup<Axes>[];
      readonly displayBlanksAs?: "gap" | "zero" | undefined;
    }
  | {
      readonly dataTable?: never;
      readonly axes?: Axes | undefined;
      /**
       * Non-empty list of chart series groups; each group shares one `kind`, group options, `data` mode, and `series`.
       *
       * @example
       * ```ts
       * groups: [
       *   {
       *     kind: "column",
       *     data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
       *     series: [{ name: "Revenue", values: [120, 150] }],
       *   },
       * ]
       * ```
       */
      readonly groups: readonly CartesianGroup<Axes>[];
      readonly displayBlanksAs?: ChartDisplayBlanksAs | undefined;
    };

export type ChartProps<Axes extends ChartAxes | undefined = ChartAxes> =
  ChartAppearance & ChartCoordinates<Axes>;

type KeysOfUnion<T> = T extends unknown ? keyof T : never;
type KnownAxes<Axes> = Axes extends ChartAxes
  ? {
      readonly [Key in keyof Axes]: Record<
        Exclude<
          keyof Axes[Key],
          KeysOfUnion<Extract<ChartAxis, { kind: Axes[Key]["kind"] }>>
        >,
        never
      >;
    }
  : unknown;

type ConnectingGroup =
  | { readonly kind: "line"; readonly stacking?: undefined }
  | { readonly kind: "scatter"; readonly line: "smooth" | "straight" };
type BlankOptions<Groups extends readonly ChartGroup[]> = [
  Extract<Groups[number], ConnectingGroup>,
] extends [never]
  ? { readonly displayBlanksAs?: "gap" | "zero" | undefined }
  : unknown;

type ForwardedChart<Props extends ChartProps> =
  number extends Props["groups"]["length"]
    ? (Props extends { axes: infer Axes extends ChartAxes }
        ? { readonly groups: readonly CartesianGroup<Axes>[] }
        : "axes" extends keyof Props
          ? unknown
          : [
                Extract<Props["groups"][number], { data: DateCategoryData }>,
              ] extends [never]
            ? unknown
            : never) &
        (Props extends { displayBlanksAs: "span" }
          ? BlankOptions<Props["groups"]>
          : unknown)
    : never;

/** Both authoring entries infer named axes from the axis declarations before checking group references. */
export interface ChartFactory<Result> {
  <
    const Axes extends ChartAxes | undefined = undefined,
    const Groups extends readonly ChartGroup[] = readonly ChartGroup[],
  >(
    props: {
      readonly axes?: Axes & NoInfer<KnownAxes<Axes>>;
      readonly groups: Groups;
    } & ChartProps<NoInfer<Axes>> &
      BlankOptions<NoInfer<Groups>>,
  ): Result;
  <const Props extends ChartProps>(
    props: Props & NoInfer<ForwardedChart<Props>>,
  ): Result;
}
export type ChartBase = ChartProps;

const chartPropsObjectSchema = z.strictObject({
  id: authorIdSchema.optional(),
  name: xmlStringSchema("Chart.name").optional(),
  placeholder: z.string().optional(),
  morphKey: morphKeySchema.optional(),
  link: linkTargetSchema.optional(),
  axes: chartAxesSchema.optional(),
  groups: z.array(chartGroupSchema).min(1).readonly(),
  colorMapOverride: colorMapSchema.optional(),
  themeOverride: themeOverrideSchema.optional(),
  title: rawChartTitleSchema.optional(),
  displayBlanksAs: rawChartDisplayBlanksAsSchema.optional(),
  legend: rawChartLegendSchema.optional(),
  dataTable: chartDataTableSchema.optional(),
  plotArea: rawChartPlotAreaSchema.optional(),
  style: rawChartStyleSchema.optional(),
  ...motionPropsShape,
});

const rawChartPropsSchema = chartPropsObjectSchema.readonly();
export const chartPropsSchema = rawChartPropsSchema.superRefine(
  (props, ctx) => {
    if (props.dataTable !== undefined && !supportsDataTable(props.groups)) {
      addChartIssue(
        ctx,
        "invalid-chart-option",
        "Chart.dataTable requires vertical category groups",
        ["dataTable"],
      );
    }
    const polarIssue = polarChartIssue(props.groups, props.axes);
    if (polarIssue)
      addChartIssue(
        ctx,
        "invalid-chart-axes",
        polarIssue.message,
        polarIssue.field.split("."),
      );
    if (
      props.groups.some((group) => group.kind === "radar") &&
      props.displayBlanksAs === "span"
    )
      addChartIssue(
        ctx,
        "invalid-chart-missing-values",
        "Radar charts do not support spanning missing values",
        ["displayBlanksAs"],
      );
    const axisless = props.groups.some(isCircularGroup);
    if (
      axisless &&
      (props.groups.length !== 1 ||
        props.axes !== undefined ||
        props.displayBlanksAs === "span")
    ) {
      addChartIssue(
        ctx,
        "invalid-chart-groups",
        "Circular charts require one axisless group",
        ["groups"],
      );
    }
  },
) as z.ZodType<ChartProps>;

export const chartAllowedPropKeys: readonly string[] = Object.keys(
  chartPropsObjectSchema.shape,
);

/** Maps a Zod validation issue inside chart authoring data to a stable `CapabilityError` code. */
export function resolveChartZodError(
  issue: z.core.$ZodIssue,
  fallbackCode: string,
): {
  readonly code: string;
  readonly message: string;
} {
  if (
    issue.code === "custom" &&
    "params" in issue &&
    isPlainRecord(issue.params) &&
    typeof issue.params["errorCode"] === "string"
  ) {
    return {
      code: issue.params["errorCode"],
      message: issue.message,
    };
  }
  const path = issue.path;
  if (issue.code === "unrecognized_keys") {
    return {
      code: "unknown-parameter",
      message: `${path.join(".") || "Chart"} contains unimplemented parameter ${issue.keys[0] ?? ""}`,
    };
  }
  const pathStr = path.map(String).join(".");
  if (pathStr === "fontSize" || pathStr.endsWith(".fontSize")) {
    return {
      code: "invalid-font-size",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.endsWith(".color") || pathStr.endsWith(".fill")) {
    return { code: "invalid-color", message: `${pathStr}: ${issue.message}` };
  }
  if (
    pathStr.startsWith("line.") ||
    pathStr.startsWith("gridlines.") ||
    pathStr.startsWith("minorGridlines.") ||
    pathStr.includes(".line.") ||
    pathStr.includes(".leaderLines.") ||
    pathStr.includes(".style.") ||
    pathStr.startsWith("style.")
  ) {
    return { code: "invalid-style", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.includes("trendlines")) {
    return {
      code: "invalid-trendline",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.includes("errorBars")) {
    return {
      code: "invalid-error-bars",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.includes("dataLabels")) {
    return {
      code: "invalid-data-labels",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr === "markers" || pathStr.endsWith(".markers")) {
    return {
      code: "invalid-scatter-markers",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.includes("marker")) {
    return { code: "invalid-marker", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.endsWith(".smooth") || pathStr === "smooth") {
    return { code: "invalid-smooth", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.endsWith(".gapWidth")) {
    return {
      code: "invalid-gap-width",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.endsWith(".overlap")) {
    return { code: "invalid-overlap", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.endsWith(".stacking")) {
    return {
      code: "invalid-stacking",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (
    pathStr === "line" ||
    (pathStr.endsWith(".line") && !pathStr.includes("series"))
  ) {
    return {
      code: "invalid-scatter-line",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.includes(".line")) {
    return { code: "invalid-style", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.includes(".axes")) {
    return {
      code: "invalid-chart-axes",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr.startsWith("axes")) {
    return { code: "invalid-axis", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.includes(".series") || pathStr.includes(".data")) {
    return { code: "invalid-data", message: `${pathStr}: ${issue.message}` };
  }
  if (pathStr.startsWith("plotArea")) {
    return {
      code: "invalid-plot-area",
      message: `${pathStr}: ${issue.message}`,
    };
  }
  if (pathStr === "legend") {
    return { code: "invalid-legend", message: issue.message };
  }
  if (pathStr === "displayBlanksAs") {
    return { code: "invalid-chart-missing-values", message: issue.message };
  }
  if (pathStr === "groups") {
    return { code: "invalid-chart-groups", message: issue.message };
  }
  return { code: fallbackCode, message: `${pathStr}: ${issue.message}` };
}

function throwChartZodError(
  error: z.ZodError,
  fallbackCode: string,
  label: string,
): never {
  const issue = error.issues[0];
  if (issue === undefined) {
    throw new CapabilityError(fallbackCode, `${label} is invalid`, undefined, {
      field: label,
    });
  }
  const resolved = resolveChartZodError(issue, fallbackCode);
  const prop = issue.code === "unrecognized_keys" ? issue.keys[0] : undefined;
  const field = zodIssueField(issue, label);
  throw new CapabilityError(resolved.code, resolved.message, undefined, {
    field,
    prop,
  });
}

/** Validates and parses a chart axis entry using the local `ChartAxis` Zod schemas. */
export function parseChartAxisBySchema(
  value: unknown,
  label: string,
  expected: ChartAxis["kind"],
): ChartAxis {
  if (!isPlainRecord(value)) {
    throw new CapabilityError(
      "invalid-axis",
      `${label} must be an object`,
      undefined,
      { field: label },
    );
  }
  if (value["kind"] !== expected) {
    throw new CapabilityError(
      "invalid-chart-axis-role",
      `${label} must declare kind "${expected}" as referenced by its chart group`,
      undefined,
      { field: `${label}.kind` },
    );
  }
  const schema =
    expected === "category"
      ? chartCategoryAxisSchema
      : expected === "date"
        ? chartDateAxisSchema
        : chartValueAxisSchema;
  const parsed = schema.safeParse(value);
  if (!parsed.success) {
    const first = parsed.error.issues[0];
    if (
      expected === "category" &&
      first?.code === "unrecognized_keys" &&
      first.keys.some((key) =>
        Object.hasOwn(rawChartValueAxisSchema.unwrap().shape, key),
      )
    ) {
      throw new CapabilityError(
        "invalid-axis",
        `${label}.${first.keys[0]} is only applicable to value axis`,
        undefined,
        { field: `${label}.${first.keys[0]}` },
      );
    }
    throwChartZodError(parsed.error, "invalid-axis", label);
  }
  return parsed.data;
}

/** Validates and parses one chart group entry via its kind-specific local Zod schema. */
export function parseChartGroupBySchema(
  value: unknown,
  label: string,
): ChartGroup {
  if (!isPlainRecord(value)) {
    throw new CapabilityError(
      "invalid-chart-groups",
      `${label} must be an object`,
      undefined,
      { field: label },
    );
  }
  const kindParsed = chartKindSchema.safeParse(value["kind"]);
  if (!kindParsed.success) {
    throw new CapabilityError(
      "unsupported-chart-kind",
      `Unsupported chart kind ${String(value["kind"])}`,
      undefined,
      { field: `${label}.kind` },
    );
  }
  const kind = kindParsed.data;
  const declaration = declarations[kind];
  for (const key of Object.keys(value)) {
    if (!Object.hasOwn(declaration.shape, key)) {
      const isKnownOtherGroupOption = knownGroupKeys.has(key);
      throw new CapabilityError(
        isKnownOtherGroupOption ? "invalid-chart-option" : "unknown-parameter",
        isKnownOtherGroupOption
          ? `${kind} chart group does not support ${key}`
          : `${label} contains unimplemented parameter ${key}`,
        undefined,
        { field: `${label}.${key}` },
      );
    }
  }
  const parsed = declaration.parse(value);
  if (!parsed.success) throwChartZodError(parsed.error, "invalid-data", label);
  return parsed.data;
}

/** Validates and parses `Chart.title` using `chartTitleSchema`. */
export function parseChartTitleBySchema(
  value: unknown,
  label: string,
): ChartTitle | undefined {
  if (value === undefined) return undefined;
  const parsed = chartTitleSchema.safeParse(value);
  if (!parsed.success) {
    throwChartZodError(parsed.error, "invalid-parameter", label);
  }
  return parsed.data;
}

/** Validates the plot frame before its final pixel bounds are known. */
export function parseChartPlotAreaBySchema(
  value: unknown,
): ChartPlotArea | undefined {
  if (value === undefined) return undefined;
  const parsed = chartPlotAreaSchema.safeParse(value);
  if (!parsed.success)
    throwChartZodError(parsed.error, "invalid-plot-area", "plotArea");
  return parsed.data;
}

/** Validates and parses `Chart.legend` using `chartLegendSchema`. */
export function parseChartLegendBySchema(
  value: unknown,
): ChartLegend | undefined {
  if (value === undefined) return undefined;
  const parsed = chartLegendSchema.safeParse(value);
  if (!parsed.success) {
    throwChartZodError(parsed.error, "invalid-legend", "legend");
  }
  return parsed.data;
}

/** Validates and parses a chart coordinate (`x` or `y`) via `chartCoordinateSchema`. */
export function parseChartCoordinateBySchema(
  value: unknown,
  label: "x" | "y",
): number {
  if (value === undefined) return 0;
  const parsed = chartCoordinateSchema.safeParse(value);
  if (!parsed.success) {
    throw new CapabilityError(
      "invalid-coordinate",
      `${label} must be a finite pixel value between -1000000 and 1000000`,
      undefined,
      { field: label === "x" ? "style.left" : "style.top" },
    );
  }
  return parsed.data;
}

/** Validates and parses a chart extent (`width` or `height`) via `chartExtentSchema`. */
export function parseChartExtentBySchema(
  value: unknown,
  label: "width" | "height",
): number {
  if (typeof value === "number" && Number.isFinite(value)) {
    if (value === 0 || pxToEmu(value) === 0) {
      throw new CapabilityError(
        "invalid-coordinate",
        `Computed ${label} is 0px; ${label} must be greater than 0px`,
        undefined,
        { field: `style.${label}` },
      );
    }
    if (value < 0 || pxToEmu(value) < 1) {
      throw new CapabilityError(
        "invalid-coordinate",
        `Computed ${label} is ${value}px; ${label} must be greater than 0px`,
        undefined,
        { field: `style.${label}` },
      );
    }
  } else {
    throw new CapabilityError(
      "invalid-coordinate",
      `${label} must be a finite positive pixel value`,
      undefined,
      { field: `style.${label}` },
    );
  }
  const parsed = chartExtentSchema.safeParse(value);
  if (!parsed.success) {
    throwChartZodError(parsed.error, "invalid-coordinate", `style.${label}`);
  }
  return parsed.data;
}

/** Validates and parses `Chart.displayBlanksAs` via `chartDisplayBlanksAsSchema`. */
export function parseChartDisplayBlanksAsBySchema(
  value: unknown,
): ChartDisplayBlanksAs | undefined {
  if (value === undefined) return undefined;
  const parsed = chartDisplayBlanksAsSchema.safeParse(value);
  if (!parsed.success) {
    throw new CapabilityError(
      "invalid-chart-missing-values",
      "Chart.displayBlanksAs must be gap, zero, or span",
      undefined,
      { field: "displayBlanksAs" },
    );
  }
  return parsed.data;
}

/** Validates an XML 1.0 string via `xmlStringSchema`. */
export function parseChartXmlTextBySchema(
  value: string,
  label: string,
): string {
  const parsed = xmlStringSchema(label).safeParse(value);
  if (!parsed.success) {
    throwChartZodError(parsed.error, "invalid-xml-character", label);
  }
  return parsed.data;
}

export type {
  BarColumnChartPoint,
  BarColumnChartSeries,
  StackedBarColumnChartSeries,
  ColumnOrBarChartGroup,
} from "./groups/bar-column/types.ts";

export type {
  LineChartPoint,
  AreaChartPoint,
  LineChartSeries,
  StackedLineChartSeries,
  AreaChartSeries,
  StackedAreaChartSeries,
  LineChartGroup,
  AreaChartGroup,
  LineOrAreaChartGroup,
} from "./groups/line-area/types.ts";

export type {
  CircularChartPoint,
  CircularChartSeries,
  IndependentCategorySeries,
  PieChartGroup,
  DoughnutChartGroup,
} from "./groups/pie-doughnut/types.ts";

export type {
  MarkerScatterPoint,
  LineScatterPoint,
  MarkerScatterSeries,
  LineScatterSeries,
  ScatterChartGroup,
} from "./groups/scatter/types.ts";

export type {
  RadarChartGroup,
  RadarChartSeries,
  FilledRadarChartSeries,
  RadarChartPoint,
  FilledRadarChartPoint,
  PolarCategoryAxis,
  PolarValueAxis,
} from "./groups/radar/types.ts";
export * from "./chart-schema-fields.ts";

export type {
  BubbleChartGroup,
  BubbleChartSeries,
  BubbleChartPoint,
} from "./groups/bubble/types.ts";

export type {
  ChartAnalysisLine,
  ChartUpDownBarStyle,
  ChartUpDownBars,
} from "./analysis-lines.ts";
