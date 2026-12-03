import { z } from "zod";

import { isSealedFont } from "#/kernel/font-seal.ts";
import { uint8ArraySchema } from "#/kernel/resource-source.ts";

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

export type FontFaceStyle = "normal" | "italic";
export const rawFontFaceStyleSchema = z.enum(["normal", "italic"]);
export const fontFaceStyleSchema: z.ZodType<FontFaceStyle> =
  rawFontFaceStyleSchema satisfies z.ZodType<
    AssertExact<
      FontFaceStyle,
      z.infer<typeof rawFontFaceStyleSchema>
    > extends true
      ? FontFaceStyle
      : never
  >;

export const fontWeightNumberSchema = z
  .number()
  .int("fontWeight must be normal, bold, or an integer between 1 and 1000")
  .min(1, "fontWeight must be normal, bold, or an integer between 1 and 1000")
  .max(
    1000,
    "fontWeight must be normal, bold, or an integer between 1 and 1000",
  );

export const fontWeightSchema = z.union([
  z.literal("normal"),
  z.literal("bold"),
  fontWeightNumberSchema,
]);

/**
 * Single font face resource declaration paired with a {@link Font}.
 *
 * When `data` is a static single-font binary and `weight` or `style` is omitted,
 * the SDK infers the effective value from `OS/2.usWeightClass` and italic metadata
 * (`OS/2.fsSelection.italic`, `OS/2.fsSelection.oblique`, or non-zero `post.italicAngle`).
 * A variable TrueType face with monochrome `glyf` outlines covers its weight and
 * italic/slant axes unless constrained by explicit `weight` or `style`.
 * Resolve pins each requested style to a static instance and uses defaults for other axes.
 * Explicit values outside the file's supported weights and styles fail validation during build.
 * When `embedFonts` is enabled, the resulting face must have TrueType outlines
 * and the owning `Font.family` must match the file's
 * native Unicode legacy family name (`Name ID 1`).
 */
export type FontFace = {
  /** OpenType numeric weight (`1..1000`); defaults to `400` when `data` is omitted. */
  readonly weight?: number | undefined;
  /** Glyph style (`"normal"` or `"italic"`); defaults to `"normal"` when `data` is omitted. */
  readonly style?: FontFaceStyle | undefined;
  /**
   * Single-font bytes.
   *
   * Content measurement and static preview accept static `TTF`, `OTF`, `WOFF`,
   * and `WOFF2` binaries, and variable monochrome TrueType (`glyf`) fonts.
   * Enabling `embedFonts` (`"subset"` or `"full"`) supports only static TrueType
   * (`glyf`) outlines and rejects other container or outline formats at emit time
   * with a typed `BuildError`.
   */
  readonly data?: Uint8Array | undefined;
};

const rawFontFaceSchema = z
  .strictObject({
    weight: fontWeightNumberSchema.optional(),
    style: rawFontFaceStyleSchema.optional(),
    data: uint8ArraySchema
      .refine((bytes) => bytes.byteLength > 0, "Font face data cannot be empty")
      .optional(),
  })
  .readonly();
/** Font files provided by the caller can be used for measurement or embedded according to build options. */
export const fontFaceSchema: z.ZodType<FontFace> =
  rawFontFaceSchema satisfies z.ZodType<
    AssertExact<FontFace, z.infer<typeof rawFontFaceSchema>> extends true
      ? FontFace
      : never
  >;

export const nonEmptyTrimmedStringSchema = z
  .string()
  .refine((value) => value.trim() !== "", "Value cannot be empty");

/** Font family and explicit measurement resources referenceable across deck themes and components. */
export type Font = {
  readonly family: string;
  readonly faces?: readonly FontFace[] | undefined;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
};

export const unsealedFontObjectSchema = z
  .strictObject({
    family: nonEmptyTrimmedStringSchema,
    faces: z.array(rawFontFaceSchema).readonly().optional(),
    substitute: z.boolean().optional(),
    embeddable: z.boolean().optional(),
  })
  .readonly();
export const sealedFontSchema = z.custom<Font>(isSealedFont);
export const rawFontSchema = z.union([
  sealedFontSchema,
  unsealedFontObjectSchema,
]);
/** Internal schema used by `font()` constructor to report exact per-field validation issues. */
export const unsealedFontSchema: z.ZodType<Font> =
  unsealedFontObjectSchema satisfies z.ZodType<
    AssertExact<Font, z.infer<typeof unsealedFontObjectSchema>> extends true
      ? Font
      : never
  >;
/** Font family and explicit measurement resources referenceable across deck themes and components. */
export const fontSchema: z.ZodType<Font> = rawFontSchema satisfies z.ZodType<
  AssertExact<Font, z.infer<typeof rawFontSchema>> extends true ? Font : never
>;

export type FontOptions = {
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
};

const rawFontOptionsSchema = z
  .strictObject({
    substitute: z.boolean().optional(),
    embeddable: z.boolean().optional(),
  })
  .readonly();
export const fontOptionsSchema: z.ZodType<FontOptions> =
  rawFontOptionsSchema satisfies z.ZodType<
    AssertExact<FontOptions, z.infer<typeof rawFontOptionsSchema>> extends true
      ? FontOptions
      : never
  >;
