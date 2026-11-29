import type { SlideLayoutDefinition } from "./masters.ts";

export const slideLayoutDefinitionSymbol = Symbol.for(
  "@pptxdk/core/slide-layout-definition",
);

/** Checks whether a runtime value was produced by `defineSlideLayout`. */
export function isSlideLayoutDefinition(
  value: unknown,
): value is SlideLayoutDefinition {
  return (
    typeof value === "object" &&
    value !== null &&
    slideLayoutDefinitionSymbol in value
  );
}
