import type {
  ImageDeclarationProps,
  ImageSource,
} from "#/capabilities/shared/image-schemas.ts";
import type { MediaPlaybackProps } from "#/capabilities/shared/media-schemas.ts";
import type { LayoutStyle } from "#/kernel/capability.ts";
import { CommonNode } from "#/kernel/document.ts";
import type { ResourceSource } from "#/kernel/resource-source.ts";

export type AudioSource = ResourceSource;
export type AudioDeclarationProps = Pick<
  ImageDeclarationProps,
  "id" | "name" | "alt"
> &
  MediaPlaybackProps & {
    readonly src: AudioSource;
    readonly poster?: ImageSource | undefined;
    readonly style?: LayoutStyle | undefined;
    /** Defaults to the value of autoPlay. */
    readonly hideDuringShow?: boolean | undefined;
  };
export type AudioNode = CommonNode<"audio", AudioDeclarationProps, LayoutStyle>;

/** Creates an editable native audio declaration without loading the audio capability. */
export function createAudioNode(props: AudioDeclarationProps): AudioNode {
  return new CommonNode("audio", "audio", props);
}
