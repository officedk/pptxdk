import {
  createLineNode,
  type LineDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";

import { motionElement } from "#/author/motion-elements.ts";
import type { TypedElement } from "#/author/typed-element.ts";

export type { TypedElement } from "#/author/typed-element.ts";

export type LineProps = LineDeclarationProps & {
  /** Lines are 1D primitives and do not support nested children or text. */
  readonly children?: never;
};

/** Declares a native `<p:cxnSp>` line or connector within the React tree. */
export function Line(props: LineProps): TypedElement<"line"> {
  return motionElement("line", {
    ...props,
    [hostNodeCreator]: createLineNode,
  }) as TypedElement<"line">;
}
