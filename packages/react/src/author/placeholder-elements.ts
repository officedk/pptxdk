import {
  createPlaceholderNode,
  type PlaceholderDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement } from "react";

import type { TypedElement } from "./typed-element.ts";

export type PlaceholderProps = PlaceholderDeclarationProps;

/** Empty direct child of Slide bound by name to a content placeholder in its layout. */
export function Placeholder(
  props: PlaceholderProps,
): TypedElement<"placeholder"> {
  return createElement("placeholder", {
    ...props,
    [hostNodeCreator]: createPlaceholderNode,
  }) as unknown as TypedElement<"placeholder">;
}
