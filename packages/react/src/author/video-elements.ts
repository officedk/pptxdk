import {
  createVideoNode,
  type VideoDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement } from "react";

import type { TypedElement } from "#/author/typed-element.ts";

export type VideoProps = VideoDeclarationProps;

/** Declares a native video and its static poster. */
export function Video(props: VideoProps): TypedElement<"video"> {
  return createElement("video", {
    ...props,
    [hostNodeCreator]: createVideoNode,
  }) as TypedElement<"video">;
}
