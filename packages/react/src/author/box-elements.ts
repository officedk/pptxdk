import { createBoxNode, type BoxDeclarationProps } from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, type Key, type ReactNode } from "react";

export type BoxProps = BoxDeclarationProps & {
  readonly key?: Key | null;
  readonly children?: ReactNode;
};

/**
 * Layout container for canvas objects. A Box containing Video or Audio belongs on a Slide, possibly inside other Boxes.
 * Visible Box backgrounds and descendants inherit its entrance only when they do not declare one.
 *
 * The local `enter` and `motion` values stay on the editable node. Inheritance is derived by the next
 * formal build from the current document, so a moved Box does not leave a stale provider context.
 */
export function Box({ children, ...props }: BoxProps): ReactNode {
  return createElement(
    "box",
    { ...props, [hostNodeCreator]: createBoxNode },
    children,
  );
}
