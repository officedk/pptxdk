import type {
  ImageDeclarationProps,
  ImageSource,
} from "#/capabilities/shared/image-schemas.ts";
import type { MediaPlaybackProps } from "#/capabilities/shared/media-schemas.ts";
import { CommonNode } from "#/kernel/document.ts";
import type { ResourceSource } from "#/kernel/resource-source.ts";

export type VideoSource = ResourceSource;
export type VideoDeclarationProps = Pick<
  ImageDeclarationProps,
  | "id"
  | "name"
  | "placeholder"
  | "morphKey"
  | "alt"
  | "geometry"
  | "style"
  | "fit"
  | "crop"
> &
  MediaPlaybackProps & {
    readonly src: VideoSource;
    readonly poster?: ImageSource | undefined;
  };
export type VideoNode = CommonNode<
  "video",
  VideoDeclarationProps,
  NonNullable<VideoDeclarationProps["style"]>
>;

/** Creates an editable native video declaration without loading the video capability. */
export function createVideoNode(props: VideoDeclarationProps): VideoNode {
  return new CommonNode("video", "video", props);
}
