import {
  createVideoNode,
  type VideoDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement } from "react";

import type { TypedElement } from "#/author/typed-element.ts";

export type VideoProps = VideoDeclarationProps;

/** Video with a static poster, directly under Slide or Box. Takes no children. */
export function Video(props: VideoProps): TypedElement<"video"> {
  return createElement("video", {
    ...props,
    [hostNodeCreator]: createVideoNode,
  }) as TypedElement<"video">;
}
