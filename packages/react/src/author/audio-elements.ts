import {
  createAudioNode,
  type AudioDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement } from "react";

import type { TypedElement } from "#/author/typed-element.ts";

export type AudioProps = AudioDeclarationProps;

/** Declares a native audio and its static poster. */
export function Audio(props: AudioProps): TypedElement<"audio"> {
  return createElement("audio", {
    ...props,
    [hostNodeCreator]: createAudioNode,
  }) as TypedElement<"audio">;
}
