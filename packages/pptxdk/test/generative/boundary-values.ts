/** Standard one-dimensional boundary probes applied to every public scalar property path. */
import type { ScalarDomainKind } from "../public-type-extractor/extract-public-types.ts";

/**
 * Numeric probes feed every number and numeric template literal. The binary oracle decides which
 * values are legal for a given property; this module never pre-classifies them.
 */
export const numberBoundaryValues: readonly number[] = Object.freeze([
  0,
  Number.EPSILON,
  0.01,
  0.5,
  1,
  -0,
  -0.01,
  -1,
  360,
  4096,
  1_000_000,
  Number.MAX_SAFE_INTEGER,
  Number.NaN,
  Number.POSITIVE_INFINITY,
  Number.NEGATIVE_INFINITY,
]);

/** String probes include empty, whitespace, numeric-looking, multilingual, control and lone surrogate. */
export const stringBoundaryValues: readonly string[] = Object.freeze([
  "",
  " ",
  "A",
  "0",
  "Line 1\nLine 2",
  'XML <&> "\'" 中文 العربية 🎯',
  "\u0000",
  "\uD800",
]);

const hexColorBoundaryValues = Object.freeze([
  "#000000",
  "#FFFFFF",
  "#2563EB",
  "#abc",
  "#GGGGGG",
  "",
]);

const isoDateBoundaryValues = Object.freeze([
  "1900-01-01",
  "2026-02-28",
  "9999-12-31",
  "2026-02-30",
  "0000-00-00",
]);

/** Returns the standard boundary probes for one scalar domain. */
export function boundaryValuesForScalar(
  scalar: ScalarDomainKind,
): readonly unknown[] {
  switch (scalar) {
    case "number":
      return numberBoundaryValues;
    case "string":
      return stringBoundaryValues;
    case "boolean":
      return [false, true];
    case "hex-color":
      return hexColorBoundaryValues;
    case "px-length":
      return ["0px", "0.5px", "120px", "-10px", "NaNpx"];
    case "pt-length":
      return ["0pt", "0.5pt", "12pt", "-10pt", "NaNpt"];
    case "percent-length":
      return ["0%", "0.5%", "100%", "-10%", "NaN%"];
    case "fr-length":
      return ["0fr", "0.5fr", "1fr", "-10fr", "NaNfr"];
    case "iso-date":
      return isoDateBoundaryValues;
  }
  return [];
}

/**
 * Empty, single-element and three-element variants cover array cardinality and per-item
 * assignment without inventing property-specific expected answers.
 */
export function arrayBoundaryVariants<Item>(
  first: Item,
  second?: Item,
  third?: Item,
): readonly (readonly Item[])[] {
  const variants: Item[][] = [[]];
  if (first !== undefined) variants.push([first]);
  if (first !== undefined && second !== undefined) {
    variants.push(
      third === undefined ? [first, second] : [first, second, third],
    );
  }
  return variants;
}
