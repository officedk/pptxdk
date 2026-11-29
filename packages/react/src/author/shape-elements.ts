import {
  createShapeNode,
  type ShapeDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import type { ReactNode } from "react";

import { motionElement } from "#/author/motion-elements.ts";

export type ShapeProps = ShapeDeclarationProps & {
  /** Native text nodes shared with Text; may contain P, Span, and SlideNumber. */
  readonly children?: ReactNode;
};

/** Declares a native object handled by the shape module within the React tree. */
export function Shape(props: ShapeProps): ReactNode {
  return motionElement("shape", {
    ...props,
    [hostNodeCreator]: createShapeNode,
  });
}
