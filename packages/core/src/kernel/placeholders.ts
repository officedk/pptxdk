import { z } from "zod";

import { BuildError } from "#/kernel/diagnostics.ts";
import { emuToPx, paragraphIndentToEmu } from "#/kernel/drawing-units.ts";
import { geometrySchema, type Geometry } from "#/kernel/geometry-schemas.ts";
import { resolvePercent } from "#/kernel/layout-protocol.ts";
import {
  flexContainerStyleKeys,
  flexItemStyleKeys,
  gridContainerStyleKeys,
  gridItemStyleKeys,
  layoutStyleShape,
  paddingStyleShape,
  type LayoutLength,
  type LayoutStyle,
  type PaddingStyle,
} from "#/kernel/layout-schemas.ts";
import {
  textStyleShape,
  visualStyleShape,
  type TextStyle,
  type ThemeContext,
  type VisualStyle,
} from "#/kernel/theme.ts";
import { xml10StringSchema } from "#/kernel/xml-values.ts";

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

export type TextList =
  | {
      readonly type: "bullet";
      readonly character?: string | undefined;
      readonly level?: number | undefined;
    }
  | {
      readonly type: "number";
      readonly style?: "arabicPeriod" | undefined;
      readonly startAt?: number | undefined;
      readonly level?: number | undefined;
    };

const singleUnicodeCharacterSchema = xml10StringSchema.refine((character) => {
  const codePoint = character.codePointAt(0);
  return (
    codePoint !== undefined && String.fromCodePoint(codePoint) === character
  );
}, "Bullet must be a single Unicode character");

export const textListBulletSchema = z
  .strictObject({
    type: z.literal("bullet"),
    character: singleUnicodeCharacterSchema.optional(),
    level: z.number().int().min(0).max(8).optional(),
  })
  .readonly();

export const textListNumberSchema = z
  .strictObject({
    type: z.literal("number"),
    style: z.literal("arabicPeriod").optional(),
    startAt: z.number().int().min(1).max(32767).optional(),
    level: z.number().int().min(0).max(8).optional(),
  })
  .readonly();

const rawTextListSchema = z.discriminatedUnion("type", [
  textListBulletSchema,
  textListNumberSchema,
]);
/** Native paragraph list schema (bullets and Arabic period numbering). */
export const textListSchema: z.ZodType<TextList> =
  rawTextListSchema satisfies z.ZodType<
    AssertExact<TextList, z.infer<typeof rawTextListSchema>> extends true
      ? TextList
      : never
  >;

export const textPlaceholderRoles = [
  "title",
  "ctrTitle",
  "subTitle",
  "body",
  "dt",
  "ftr",
  "hdr",
] as const;

export type TextPlaceholderRole = (typeof textPlaceholderRoles)[number];
const rawTextPlaceholderRoleSchema = z.enum(textPlaceholderRoles);
export const textPlaceholderRoleSchema: z.ZodType<TextPlaceholderRole> =
  rawTextPlaceholderRoleSchema satisfies z.ZodType<
    AssertExact<
      TextPlaceholderRole,
      z.infer<typeof rawTextPlaceholderRoleSchema>
    > extends true
      ? TextPlaceholderRole
      : never
  >;

export const contentPlaceholderRoles = [
  ...textPlaceholderRoles,
  "pic",
  "clipArt",
  "tbl",
  "chart",
  "content",
  "obj",
  "sldNum",
  "dgm",
  "media",
] as const;

/** Placeholder roles. `content` leaves the OOXML `type` attribute absent and `obj` writes it explicitly. */
export type ContentPlaceholderRole = (typeof contentPlaceholderRoles)[number];

/** Roles a slide layout may declare. `hdr` is native only on notes and handout masters. */
export type LayoutContentPlaceholderRole = Exclude<
  ContentPlaceholderRole,
  "hdr"
>;
export const layoutPlaceholderRoles: readonly LayoutContentPlaceholderRole[] =
  contentPlaceholderRoles.filter(
    (role): role is LayoutContentPlaceholderRole => role !== "hdr",
  );
const rawLayoutPlaceholderRoleSchema = z.enum(layoutPlaceholderRoles);

/**
 * Placeholder roles accepted by desktop Microsoft PowerPoint on `<p:sldMaster>` (`slideMaster*.xml`).
 * PowerPoint refuses to open (`HRESULT E_FAIL`) slide masters with any other `<p:ph type>` or an omitted `type`.
 */
export const masterPlaceholderRoles = [
  "title",
  "body",
  "dt",
  "sldNum",
  "ftr",
  "hdr",
] as const;

export type MasterPlaceholderRole = (typeof masterPlaceholderRoles)[number];
const rawMasterPlaceholderRoleSchema = z.enum(masterPlaceholderRoles);
export const masterPlaceholderRoleSchema: z.ZodType<MasterPlaceholderRole> =
  rawMasterPlaceholderRoleSchema satisfies z.ZodType<
    AssertExact<
      MasterPlaceholderRole,
      z.infer<typeof rawMasterPlaceholderRoleSchema>
    > extends true
      ? MasterPlaceholderRole
      : never
  >;

const rawPlaceholderRoleSchema = z.enum(contentPlaceholderRoles);
export const placeholderRoleSchema: z.ZodType<ContentPlaceholderRole> =
  rawPlaceholderRoleSchema satisfies z.ZodType<
    AssertExact<
      ContentPlaceholderRole,
      z.infer<typeof rawPlaceholderRoleSchema>
    > extends true
      ? ContentPlaceholderRole
      : never
  >;

export type PlaceholderSize = "full" | "half" | "quarter";
const rawPlaceholderSizeSchema = z.enum(["full", "half", "quarter"]);
/** Official OOXML ST_PlaceholderSize values for placeholder slots. */
export const placeholderSizeSchema: z.ZodType<PlaceholderSize> =
  rawPlaceholderSizeSchema satisfies z.ZodType<
    AssertExact<
      PlaceholderSize,
      z.infer<typeof rawPlaceholderSizeSchema>
    > extends true
      ? PlaceholderSize
      : never
  >;

export type PlaceholderOrient = "horz" | "vert";
const rawPlaceholderOrientSchema = z.enum(["horz", "vert"]);
export const placeholderOrientSchema: z.ZodType<PlaceholderOrient> =
  rawPlaceholderOrientSchema satisfies z.ZodType<
    AssertExact<
      PlaceholderOrient,
      z.infer<typeof rawPlaceholderOrientSchema>
    > extends true
      ? PlaceholderOrient
      : never
  >;

export const maximumParagraphIndentEmu = 51_206_400;
export const maximumParagraphIndentPx = emuToPx(maximumParagraphIndentEmu);

export const paragraphMarginLeftSchema = z
  .number()
  .nonnegative()
  .refine(
    (px) => paragraphIndentToEmu(px) <= maximumParagraphIndentEmu,
    "Left margin exceeds the DrawingML paragraph margin range",
  );
export const paragraphIndentSchema = z
  .number()
  .refine(
    (px) => Math.abs(paragraphIndentToEmu(px)) <= maximumParagraphIndentEmu,
    "Indent exceeds the DrawingML paragraph indent range",
  );

/**
 * Paragraph and run properties valid on DrawingML `<a:lvl1pPr>`..`<a:lvl9pPr>` list levels.
 * Text-body attributes (`verticalAlign`, `textWrap`) belong on `<a:bodyPr>` (`PlaceholderStyle`),
 * never on paragraph-level style entries.
 */
export type PlaceholderLevelStyle = Omit<
  TextStyle,
  "verticalAlign" | "textWrap"
> & {
  readonly list?: TextList | undefined;
  readonly marginLeft?: number | undefined;
  readonly indent?: number | undefined;
  readonly spacingBefore?: number | undefined;
};

const rawPlaceholderLevelStyleSchema = z
  .strictObject({
    fontFamily: textStyleShape.fontFamily,
    eastAsianFontFamily: textStyleShape.eastAsianFontFamily,
    fontSize: textStyleShape.fontSize,
    fontWeight: textStyleShape.fontWeight,
    fontStyle: textStyleShape.fontStyle,
    color: textStyleShape.color,
    lineHeight: textStyleShape.lineHeight,
    align: textStyleShape.align,
    spacingAfter: textStyleShape.spacingAfter,
    letterSpacing: textStyleShape.letterSpacing,
    textTransform: textStyleShape.textTransform,
    textDecoration: textStyleShape.textDecoration,
    textStroke: textStyleShape.textStroke,
    textShadow: textStyleShape.textShadow,
    lang: textStyleShape.lang,
    list: rawTextListSchema.optional(),
    marginLeft: paragraphMarginLeftSchema.optional(),
    indent: paragraphIndentSchema.optional(),
    spacingBefore: z.number().finite().nonnegative().optional(),
  })
  .readonly();
export const placeholderLevelStyleSchema: z.ZodType<PlaceholderLevelStyle> =
  rawPlaceholderLevelStyleSchema satisfies z.ZodType<
    AssertExact<
      PlaceholderLevelStyle,
      z.infer<typeof rawPlaceholderLevelStyleSchema>
    > extends true
      ? PlaceholderLevelStyle
      : never
  >;

export type PlaceholderListStyles = {
  readonly 1?: PlaceholderLevelStyle | undefined;
  readonly 2?: PlaceholderLevelStyle | undefined;
  readonly 3?: PlaceholderLevelStyle | undefined;
  readonly 4?: PlaceholderLevelStyle | undefined;
  readonly 5?: PlaceholderLevelStyle | undefined;
  readonly 6?: PlaceholderLevelStyle | undefined;
  readonly 7?: PlaceholderLevelStyle | undefined;
  readonly 8?: PlaceholderLevelStyle | undefined;
  readonly 9?: PlaceholderLevelStyle | undefined;
};

const rawPlaceholderListStylesSchema = z
  .strictObject({
    1: rawPlaceholderLevelStyleSchema.optional(),
    2: rawPlaceholderLevelStyleSchema.optional(),
    3: rawPlaceholderLevelStyleSchema.optional(),
    4: rawPlaceholderLevelStyleSchema.optional(),
    5: rawPlaceholderLevelStyleSchema.optional(),
    6: rawPlaceholderLevelStyleSchema.optional(),
    7: rawPlaceholderLevelStyleSchema.optional(),
    8: rawPlaceholderLevelStyleSchema.optional(),
    9: rawPlaceholderLevelStyleSchema.optional(),
  })
  .readonly();
export const placeholderListStylesSchema: z.ZodType<PlaceholderListStyles> =
  rawPlaceholderListStylesSchema satisfies z.ZodType<
    AssertExact<
      PlaceholderListStyles,
      z.infer<typeof rawPlaceholderListStylesSchema>
    > extends true
      ? PlaceholderListStyles
      : never
  >;

export type PlaceholderStyle = LayoutStyle &
  PaddingStyle &
  TextStyle &
  VisualStyle;

const rawPlaceholderStyleSchema = z
  .strictObject({
    ...layoutStyleShape,
    ...paddingStyleShape,
    ...textStyleShape,
    ...visualStyleShape,
  })
  .readonly();
export const placeholderStyleSchema: z.ZodType<PlaceholderStyle> =
  rawPlaceholderStyleSchema satisfies z.ZodType<
    AssertExact<
      PlaceholderStyle,
      z.infer<typeof rawPlaceholderStyleSchema>
    > extends true
      ? PlaceholderStyle
      : never
  >;

/**
 * Authoritative list of flow box-model, display, Flex/Grid, sizing-bound, and stacking
 * properties disallowed on fixed placeholder slots. Shared between resolve-time rejection
 * (`validatePlaceholderSlotStyle`) and import-time sanitization (`sanitizePlaceholderSlotStyle`).
 */
export const placeholderForbiddenStyleKeys = [
  "display",
  ...flexContainerStyleKeys,
  ...gridContainerStyleKeys,
  ...flexItemStyleKeys,
  ...gridItemStyleKeys,
  "alignSelf",
  "margin",
  "marginTop",
  "marginRight",
  "marginBottom",
  "marginLeft",
  "minWidth",
  "minHeight",
  "maxWidth",
  "maxHeight",
  "aspectRatio",
  "zIndex",
] as const;

const placeholderForbiddenStyleKeySet: ReadonlySet<string> = new Set(
  placeholderForbiddenStyleKeys,
);

/** Reports whether a `(key, value)` style entry is permitted on a fixed placeholder slot. */
export function isPlaceholderSlotStylePropertyAllowed(
  key: string,
  value: unknown,
): boolean {
  if (placeholderForbiddenStyleKeySet.has(key)) return false;
  if (key === "position" && value !== undefined && value !== "absolute") {
    return false;
  }
  return true;
}

/**
 * Strips flow-only and non-absolute positioning properties forbidden on fixed placeholder
 * slots, then validates the remaining entries against the target slot style schema.
 */
export function sanitizePlaceholderSlotStyle<T extends Record<string, unknown>>(
  candidate: Readonly<Record<string, unknown>>,
  schema: z.ZodType<T>,
): T | undefined {
  const allowed: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(candidate)) {
    if (value === undefined) continue;
    if (!isPlaceholderSlotStylePropertyAllowed(key, value)) continue;
    allowed[key] = value;
  }
  if (Object.keys(allowed).length === 0) return undefined;
  const direct = schema.safeParse(allowed);
  if (direct.success) {
    return Object.keys(direct.data).length > 0 ? direct.data : undefined;
  }
  const cleaned: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(allowed)) {
    if (schema.safeParse({ [key]: value }).success) {
      cleaned[key] = value;
    }
  }
  if (Object.keys(cleaned).length === 0) return undefined;
  const reparsed = schema.safeParse(cleaned);
  return reparsed.success && Object.keys(reparsed.data).length > 0
    ? reparsed.data
    : undefined;
}

/**
 * Rejects flow box-model, display/hiding, non-absolute positioning, and Flex/Grid container or
 * item properties on fixed slot styles (master/layout placeholder definitions and
 * footer/date/slide-number overrides).
 *
 * Fixed slots resolve canvas coordinates (`left`/`top`/`right`/`bottom`/`inset`/`width`/`height`)
 * plus padding, text, and visual styles outside Yoga/Grid flow. Any flow-only property cannot
 * affect output, so resolve rejects it with the public `invalid-style` code instead of silently
 * ignoring author intent.
 */
export function validatePlaceholderSlotStyle(
  style: unknown,
  path: string,
  fieldPrefix = "style",
): void {
  if (typeof style !== "object" || style === null || Array.isArray(style))
    return;
  const record = style as Readonly<Record<string, unknown>>;
  if (record["position"] !== undefined && record["position"] !== "absolute") {
    throw new BuildError([
      {
        code: "invalid-style",
        path,
        field: `${fieldPrefix}.position`,
        message: 'position on placeholder slot styles only supports "absolute"',
      },
    ]);
  }
  for (const key of placeholderForbiddenStyleKeys) {
    if (record[key] === undefined) continue;
    throw new BuildError([
      {
        code: "invalid-style",
        path,
        field: `${fieldPrefix}.${key}`,
        message: `${key} is not applicable to placeholder slot styles`,
      },
    ]);
  }
}

export type LayoutPlaceholderSpec<
  Role extends ContentPlaceholderRole = LayoutContentPlaceholderRole,
> = {
  readonly type: Role;
  readonly idx?: number | undefined;
  readonly size?: PlaceholderSize | undefined;
  readonly orient?: PlaceholderOrient | undefined;
  readonly hasCustomPrompt?: boolean | undefined;
  readonly name?: string | undefined;
  readonly geometry?: Geometry | undefined;
  readonly style?: PlaceholderStyle | undefined;
  readonly listStyles?: PlaceholderListStyles | undefined;
  readonly promptText?: string | undefined;
};

const placeholderSpecFields = {
  idx: z.number().int().nonnegative().optional(),
  size: rawPlaceholderSizeSchema.optional(),
  orient: rawPlaceholderOrientSchema.optional(),
  hasCustomPrompt: z.boolean().optional(),
  name: z.string().optional(),
  geometry: geometrySchema.optional(),
  style: rawPlaceholderStyleSchema.optional(),
  listStyles: rawPlaceholderListStylesSchema.optional(),
  promptText: z.string().optional(),
};

const rawLayoutPlaceholderSpecSchema = z
  .strictObject({
    type: rawLayoutPlaceholderRoleSchema,
    ...placeholderSpecFields,
  })
  .readonly();
export const layoutPlaceholderSpecSchema: z.ZodType<LayoutPlaceholderSpec> =
  rawLayoutPlaceholderSpecSchema satisfies z.ZodType<
    AssertExact<
      LayoutPlaceholderSpec,
      z.infer<typeof rawLayoutPlaceholderSpecSchema>
    > extends true
      ? LayoutPlaceholderSpec
      : never
  >;

export type MasterPlaceholderSpec =
  LayoutPlaceholderSpec<MasterPlaceholderRole>;
const rawMasterPlaceholderSpecSchema = z
  .strictObject({
    type: rawMasterPlaceholderRoleSchema,
    ...placeholderSpecFields,
  })
  .readonly();
export const masterPlaceholderSpecSchema: z.ZodType<MasterPlaceholderSpec> =
  rawMasterPlaceholderSpecSchema satisfies z.ZodType<
    AssertExact<
      MasterPlaceholderSpec,
      z.infer<typeof rawMasterPlaceholderSpecSchema>
    > extends true
      ? MasterPlaceholderSpec
      : never
  >;

export type PlaceholderMap = Readonly<Record<string, LayoutPlaceholderSpec>>;
export type EmptyPlaceholderMap = Readonly<
  Record<never, LayoutPlaceholderSpec>
>;
export type MasterPlaceholderMap = Readonly<
  Record<string, MasterPlaceholderSpec>
>;

export const placeholderMapSchema: z.ZodType<PlaceholderMap> = z
  .record(z.string().min(1), rawLayoutPlaceholderSpecSchema)
  .readonly();

export const masterPlaceholderMapSchema: z.ZodType<MasterPlaceholderMap> = z
  .record(z.string().min(1), rawMasterPlaceholderSpecSchema)
  .readonly();

export type MasterTextStyles = {
  readonly titleStyle?: PlaceholderListStyles | undefined;
  readonly bodyStyle?: PlaceholderListStyles | undefined;
  readonly otherStyle?: PlaceholderListStyles | undefined;
};

const rawMasterTextStylesSchema = z
  .strictObject({
    titleStyle: rawPlaceholderListStylesSchema.optional(),
    bodyStyle: rawPlaceholderListStylesSchema.optional(),
    otherStyle: rawPlaceholderListStylesSchema.optional(),
  })
  .readonly();
export const masterTextStylesSchema: z.ZodType<MasterTextStyles> =
  rawMasterTextStylesSchema satisfies z.ZodType<
    AssertExact<
      MasterTextStyles,
      z.infer<typeof rawMasterTextStylesSchema>
    > extends true
      ? MasterTextStyles
      : never
  >;

export type NativePlaceholderRef = {
  readonly type: ContentPlaceholderRole;
  readonly idx?: number | undefined;
  readonly size?: PlaceholderSize | undefined;
  readonly orient?: PlaceholderOrient | undefined;
  readonly hasCustomPrompt?: boolean | undefined;
};

const rawNativePlaceholderRefSchema = z
  .strictObject({
    type: rawPlaceholderRoleSchema,
    idx: z.number().int().nonnegative().optional(),
    size: rawPlaceholderSizeSchema.optional(),
    orient: rawPlaceholderOrientSchema.optional(),
    hasCustomPrompt: z.boolean().optional(),
  })
  .readonly();
export const nativePlaceholderRefSchema: z.ZodType<NativePlaceholderRef> =
  rawNativePlaceholderRefSchema satisfies z.ZodType<
    AssertExact<
      NativePlaceholderRef,
      z.infer<typeof rawNativePlaceholderRefSchema>
    > extends true
      ? NativePlaceholderRef
      : never
  >;

export type PlaceholderResolutionContext = {
  readonly key?: string;
  readonly nativeRef: NativePlaceholderRef;
  readonly masterTheme: ThemeContext;
  readonly masterTextStyles?: MasterTextStyles;
  readonly masterPlaceholder?: MasterPlaceholderSpec;
  readonly layoutPlaceholder?: LayoutPlaceholderSpec;
  readonly slideDimensions?: {
    readonly width: number;
    readonly height: number;
  };
};

export type PlaceholderBoxLayer = {
  readonly style?: Readonly<Record<string, unknown>> | undefined;
};

function resolvePlaceholderScalar(
  value: unknown,
  basis: number | undefined,
): number | undefined {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (basis !== undefined && typeof value === "string") {
    return resolvePercent(value as LayoutLength, basis);
  }
  return undefined;
}

/**
 * Cascades box coordinates (`left`/`right`/`inset`/`width` and `top`/`bottom`/`inset`/`height`)
 * across Master -> Layout -> Slide placeholder style layers, resolving percentages against `slideDimensions`.
 */
export function resolvePlaceholderBoxFromLayers(
  layers: readonly (PlaceholderBoxLayer | undefined)[],
  slideDimensions?: { readonly width: number; readonly height: number },
): {
  readonly x: unknown;
  readonly y: unknown;
  readonly width: unknown;
  readonly height: unknown;
} {
  let accLeft: unknown;
  let accRight: unknown;
  let accWidth: unknown;
  let accTop: unknown;
  let accBottom: unknown;
  let accHeight: unknown;

  for (const layer of layers) {
    if (layer === undefined) continue;
    const style =
      typeof layer.style === "object" &&
      layer.style !== null &&
      !Array.isArray(layer.style)
        ? layer.style
        : undefined;
    if (style === undefined) continue;
    const hasOwn = (obj: Readonly<Record<string, unknown>>, key: string) =>
      Object.hasOwn(obj, key) && obj[key] !== undefined;
    const hasLeft = hasOwn(style, "left") || hasOwn(style, "inset");
    const hasRight = hasOwn(style, "right") || hasOwn(style, "inset");
    const hasWidth = hasOwn(style, "width");
    const hasTop = hasOwn(style, "top") || hasOwn(style, "inset");
    const hasBottom = hasOwn(style, "bottom") || hasOwn(style, "inset");
    const hasHeight = hasOwn(style, "height");

    if (hasRight && !hasLeft) accLeft = undefined;
    if (hasLeft && !hasRight && hasWidth) accRight = undefined;
    if (hasLeft) {
      accLeft = hasOwn(style, "left") ? style["left"] : style["inset"];
    }
    if (hasRight) {
      accRight = hasOwn(style, "right") ? style["right"] : style["inset"];
    }
    if (hasWidth) {
      accWidth = style["width"];
    }

    if (hasBottom && !hasTop) accTop = undefined;
    if (hasTop && !hasBottom && hasHeight) accBottom = undefined;
    if (hasTop) {
      accTop = hasOwn(style, "top") ? style["top"] : style["inset"];
    }
    if (hasBottom) {
      accBottom = hasOwn(style, "bottom") ? style["bottom"] : style["inset"];
    }
    if (hasHeight) {
      accHeight = style["height"];
    }
  }

  const leftNum = resolvePlaceholderScalar(accLeft, slideDimensions?.width);
  const rightNum = resolvePlaceholderScalar(accRight, slideDimensions?.width);
  const widthNum = resolvePlaceholderScalar(accWidth, slideDimensions?.width);
  let resolvedX: unknown = leftNum ?? accLeft;
  let resolvedWidth: unknown = widthNum ?? accWidth;
  if (
    slideDimensions !== undefined &&
    leftNum !== undefined &&
    rightNum !== undefined &&
    widthNum === undefined
  ) {
    resolvedWidth = slideDimensions.width - leftNum - rightNum;
  } else if (
    slideDimensions !== undefined &&
    leftNum === undefined &&
    rightNum !== undefined &&
    widthNum !== undefined
  ) {
    resolvedX = slideDimensions.width - rightNum - widthNum;
  }

  const topNum = resolvePlaceholderScalar(accTop, slideDimensions?.height);
  const bottomNum = resolvePlaceholderScalar(
    accBottom,
    slideDimensions?.height,
  );
  const heightNum = resolvePlaceholderScalar(
    accHeight,
    slideDimensions?.height,
  );
  let resolvedY: unknown = topNum ?? accTop;
  let resolvedHeight: unknown = heightNum ?? accHeight;
  if (
    slideDimensions !== undefined &&
    topNum !== undefined &&
    bottomNum !== undefined &&
    heightNum === undefined
  ) {
    resolvedHeight = slideDimensions.height - topNum - bottomNum;
  } else if (
    slideDimensions !== undefined &&
    topNum === undefined &&
    bottomNum !== undefined &&
    heightNum !== undefined
  ) {
    resolvedY = slideDimensions.height - bottomNum - heightNum;
  }

  return {
    x: resolvedX,
    y: resolvedY,
    width: resolvedWidth,
    height: resolvedHeight,
  };
}

const baseAuthorKeyByRole: Readonly<Record<ContentPlaceholderRole, string>> = {
  title: "title",
  ctrTitle: "ctrTitle",
  subTitle: "subTitle",
  body: "body",
  content: "content",
  obj: "content",
  pic: "pic",
  clipArt: "clipArt",
  tbl: "tbl",
  chart: "chart",
  dt: "dt",
  ftr: "ftr",
  sldNum: "sldNum",
  hdr: "hdr",
  dgm: "dgm",
  media: "media",
};

/**
 * Allocates deterministic unique author keys for placeholders on a SlideLayout or SlideMaster.
 *
 * Never infers semantic column/side names from coordinates. When multiple placeholders share the
 * same base role (e.g. two `body` slots with `idx=1` and `idx=3`), disambiguates deterministically
 * via `${base}-${idx}` (falling back to `-2`, `-3` in XML order if needed).
 */
export function allocatePlaceholderAuthorKeys(
  specs: readonly {
    readonly type: ContentPlaceholderRole;
    readonly idx?: number | undefined;
  }[],
): readonly string[] {
  const counts = new Map<string, number>();
  const bases = specs.map((spec) => baseAuthorKeyByRole[spec.type]);
  for (const base of bases) {
    counts.set(base, (counts.get(base) ?? 0) + 1);
  }
  const used = new Set<string>();
  return specs.map((spec, index) => {
    const base = bases[index]!;
    const count = counts.get(base) ?? 1;
    const preferred =
      count === 1
        ? base
        : spec.idx !== undefined
          ? `${base}-${spec.idx}`
          : base;
    if (!used.has(preferred)) {
      used.add(preferred);
      return preferred;
    }
    let suffix = 2;
    while (used.has(`${preferred}-${suffix}`)) {
      suffix += 1;
    }
    const unique = `${preferred}-${suffix}`;
    used.add(unique);
    return unique;
  });
}

/** Minimal placeholder shape needed to match a slide `<p:ph>` reference onto a slot. */
type PlaceholderKeyLookup = Readonly<
  Record<
    string,
    Pick<LayoutPlaceholderSpec<ContentPlaceholderRole>, "type" | "idx">
  >
>;

/**
 * Matches a slide `<p:ph>` reference onto a layout placeholder slot per ECMA-376 §19.3.1.36:
 * `@idx` matches first; when `@idx` is absent, matches `@type` (preferring an unindexed slot).
 */
export function matchLayoutPlaceholderKey(
  placeholders: PlaceholderKeyLookup | undefined,
  ref: {
    readonly type?: ContentPlaceholderRole | undefined;
    readonly idx?: number | undefined;
  },
): string | undefined {
  if (placeholders === undefined) return undefined;
  const entries = Object.entries(placeholders);
  if (ref.idx !== undefined) {
    const byIdx = entries.find(([, spec]) => spec.idx === ref.idx);
    if (byIdx !== undefined) return byIdx[0];
    return undefined;
  }
  if (ref.type !== undefined) {
    const unindexedByType = entries.find(
      ([, spec]) => spec.idx === undefined && spec.type === ref.type,
    );
    if (unindexedByType !== undefined) return unindexedByType[0];
    const anyByType = entries.find(([, spec]) => spec.type === ref.type);
    if (anyByType !== undefined) return anyByType[0];
  }
  return undefined;
}

/**
 * Matches a layout or slide placeholder onto its parent master placeholder by role (not `@idx`).
 */
export function matchMasterPlaceholderSpec(
  masterPlaceholders:
    | Readonly<Record<string, MasterPlaceholderSpec>>
    | undefined,
  role: ContentPlaceholderRole,
): MasterPlaceholderSpec | undefined {
  if (masterPlaceholders === undefined) return undefined;
  const specs = Object.values(masterPlaceholders);
  const exact = specs.find((spec) => spec.type === role);
  if (exact !== undefined) return exact;
  switch (role) {
    case "ctrTitle":
      return specs.find((spec) => spec.type === "title");
    case "subTitle":
    case "content":
    case "obj":
    case "pic":
    case "clipArt":
    case "tbl":
    case "chart":
    case "dgm":
    case "media":
      return specs.find((spec) => spec.type === "body");
    case "title":
    case "body":
    case "dt":
    case "ftr":
    case "sldNum":
    case "hdr":
      return undefined;
  }
  return role satisfies never;
}

/** Selects the master `<p:txStyles>` bucket (`titleStyle`, `bodyStyle`, `otherStyle`) for a role. */
export function masterTextStyleCategoryForRole(
  role: ContentPlaceholderRole,
): "titleStyle" | "bodyStyle" | "otherStyle" {
  switch (role) {
    case "title":
    case "ctrTitle":
      return "titleStyle";
    case "body":
    case "subTitle":
    case "content":
    case "obj":
    case "pic":
    case "clipArt":
    case "tbl":
    case "chart":
    case "dgm":
    case "media":
      return "bodyStyle";
    case "dt":
    case "ftr":
    case "sldNum":
    case "hdr":
      return "otherStyle";
  }
  return role satisfies never;
}
