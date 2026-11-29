import {
  createPlaceholderNode,
  type PlaceholderDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement } from "react";

import type { TypedElement } from "./typed-element.ts";

export type PlaceholderProps = PlaceholderDeclarationProps;

/** Declares an unpopulated native content placeholder bound to a layout placeholder slot. */
export function Placeholder(
  props: PlaceholderProps,
): TypedElement<"placeholder"> {
  return createElement("placeholder", {
    ...props,
    [hostNodeCreator]: createPlaceholderNode,
  }) as unknown as TypedElement<"placeholder">;
}
