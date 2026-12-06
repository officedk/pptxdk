import { readFileSync } from "node:fs";

import { font, linearGradient, radialGradient } from "@officedk/pptxdk";
import type { TextAuthorProps } from "@officedk/pptxdk/vanilla";

import { encodePng } from "../../helpers/png.ts";

/** Text, placeholder, and footer styles share this author style vocabulary. */
export type AuthorStyleVariant = NonNullable<TextAuthorProps["style"]>;

export const authorSchemeColors = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "bg1",
  "tx1",
  "bg2",
  "tx2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

export const authorItalicFont = font(
  "Author Value Italic",
  [
    {
      weight: 400,
      style: "normal",
      data: readFileSync(
        new URL("../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
    {
      weight: 400,
      style: "italic",
      data: readFileSync(
        new URL("../../assets/fonts/Jost-400-Italic.ttf", import.meta.url),
      ),
    },
    {
      weight: 700,
      style: "normal",
      data: readFileSync(
        new URL("../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
      ),
    },
    {
      weight: 700,
      style: "italic",
      data: readFileSync(
        new URL("../../assets/fonts/Jost-700-BoldItalic.ttf", import.meta.url),
      ),
    },
  ],
  { substitute: true },
);

const backgroundPositions = [
  "center",
  "top",
  "bottom",
  "left",
  "right",
  "top left",
  "top right",
  "bottom left",
  "bottom right",
] as const;

const backgroundFits = ["fill", "cover", "contain"] as const;

const imageBytes = (() => {
  const image = { width: 2, height: 2, data: new Uint8Array(2 * 2 * 4) };
  for (let index = 0; index < image.data.length; index += 4) {
    image.data.set([0x25, 0x63, 0xeb, 255], index);
  }
  return encodePng(image);
})();

/**
 * One author style value per variant so capability scenarios can cover the shared style
 * vocabulary without repeating the same combination at every embedding site.
 */
export const authorStyleVariants: readonly AuthorStyleVariant[] = [
  ...authorSchemeColors.map((color) => ({ color })),
  { color: linearGradient(90, "#2563EB", "#7C3AED") },
  { color: radialGradient("#F8FAFC", "#0F172A") },
  ...authorSchemeColors.map((background) => ({ background })),
  { background: "none" },
  { background: linearGradient(45, "#2563EB", "#7C3AED") },
  { background: radialGradient("#FDF2F8", "#831843") },
  ...backgroundPositions.map((position, index) => ({
    background: {
      image: imageBytes,
      fit: backgroundFits[index % backgroundFits.length]!,
      position,
    },
  })),
  { background: { image: imageBytes, fit: "fill" } },
  { background: { image: imageBytes, fit: "cover" } },
  { background: { image: imageBytes, fit: "contain" } },
  { border: "none" },
  { border: { style: "solid", color: "#0F172A", width: 1 } },
  { border: { style: "dotted", color: "#0F172A", width: 1 } },
  { border: { style: "dashed", color: "#0F172A", width: 1 } },
  { boxShadow: "none" },
  { display: "block" },
  { display: "none" },
  { inset: "auto" },
  { width: "auto" },
  { position: "relative" },
  { position: "static" },
  { position: "absolute" },
  { textDecoration: "none" },
  { textDecoration: "underline" },
  { textDecoration: "line-through" },
  { textShadow: "none" },
  { textStroke: "none" },
  { textStroke: { style: "solid", color: "#0F172A", width: 1 } },
  { textStroke: { style: "dotted", color: "#0F172A", width: 1 } },
  { textStroke: { style: "dashed", color: "#0F172A", width: 1 } },
  { textTransform: "none" },
  { textTransform: "uppercase" },
  { textWrap: "normal" },
  { textWrap: "nowrap" },
  { fontWeight: "normal" },
  { fontWeight: "bold" },
  { fontFamily: authorItalicFont },
  { eastAsianFontFamily: "major" },
  { eastAsianFontFamily: "minor" },
  ...(["left", "center", "right", "justify"] as const).map((align) => ({
    align,
  })),
  ...(["top", "middle", "bottom"] as const).map((verticalAlign) => ({
    verticalAlign,
  })),
  // Color-bearing nested style slots (borders, shadows, strokes) need every scheme color.
  ...authorSchemeColors.map((color) => ({
    border: { style: "solid" as const, color, width: 1 },
  })),
  ...authorSchemeColors.map((color) => ({
    textStroke: { style: "solid" as const, color, width: 1 },
  })),
  ...authorSchemeColors.map((color) => ({
    boxShadow: { color, blur: 4, distance: 2, angle: 45 },
  })),
  ...authorSchemeColors.map((color) => ({
    textShadow: { color, blur: 4, distance: 2, angle: 45 },
  })),
];

const visualStyleKeys = [
  "background",
  "border",
  "borderRadius",
  "opacity",
  "boxShadow",
  "softEdge",
  "rotate",
  "flipH",
  "flipV",
] as const;

const textStyleKeys = [
  "fontFamily",
  "eastAsianFontFamily",
  "fontSize",
  "fontWeight",
  "fontStyle",
  "color",
  "lineHeight",
  "verticalAlign",
  "align",
  "spacingAfter",
  "letterSpacing",
  "textTransform",
  "textDecoration",
  "textStroke",
  "textShadow",
  "textWrap",
  "lang",
] as const;

function omitStyleKeys(
  variant: AuthorStyleVariant,
  keys: readonly string[],
): AuthorStyleVariant {
  const omitted = new Set(keys);
  return Object.fromEntries(
    Object.entries(variant).filter(([key]) => !omitted.has(key)),
  );
}

function sanitizeStaticSlotStyle(
  variant: AuthorStyleVariant,
): AuthorStyleVariant {
  return Object.fromEntries(
    Object.entries(variant).filter(([key, value]) => {
      if (key === "display") return false;
      if (key === "position" && value !== "absolute") return false;
      return true;
    }),
  );
}

/** Fixed master/layout placeholder slot styles exclude flow display and non-absolute positioning. */
export const placeholderSlotStyleVariants: readonly AuthorStyleVariant[] =
  authorStyleVariants
    .map((variant) => sanitizeStaticSlotStyle(variant))
    .filter((variant) => Object.keys(variant).length > 0);

/** Footer slot styles exclude visual style fields and flow-only slot layout fields. */
export const footerStyleVariants: readonly AuthorStyleVariant[] =
  placeholderSlotStyleVariants
    .map((variant) => omitStyleKeys(variant, visualStyleKeys))
    .filter((variant) => Object.keys(variant).length > 0);

/** Placeholder declarations accept layout and visual styles but no text run styles. */
export const placeholderDeclarationStyleVariants: readonly AuthorStyleVariant[] =
  authorStyleVariants.map((variant) => omitStyleKeys(variant, textStyleKeys));
