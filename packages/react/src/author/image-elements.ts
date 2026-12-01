import {
  createImageNode,
  type ImageDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import type { ReactNode } from "react";

import { motionElement } from "#/author/motion-elements.ts";
import type { TypedElement } from "#/author/typed-element.ts";

export type { TypedElement } from "#/author/typed-element.ts";

export type ImageProps = ImageDeclarationProps & {
  readonly children?: ReactNode;
};

/** Native image on the canvas. Takes no children. */
export function Image(props: ImageProps): TypedElement<"image"> {
  return motionElement("image", {
    ...props,
    [hostNodeCreator]: createImageNode,
  }) as TypedElement<"image">;
}
