import type { AudioDeclarationProps } from "#/capabilities/shared/media-schemas.ts";
import type { LayoutStyle } from "#/kernel/capability.ts";
import { CommonNode } from "#/kernel/document.ts";
import type { ResourceSource } from "#/kernel/resource-source.ts";

export type AudioSource = ResourceSource;
export type { AudioDeclarationProps };
export type AudioNode = CommonNode<"audio", AudioDeclarationProps, LayoutStyle>;

/** Creates an editable native audio declaration without loading the audio capability. */
export function createAudioNode(props: AudioDeclarationProps): AudioNode {
  return new CommonNode("audio", "audio", props);
}
