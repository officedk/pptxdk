import type { VideoDeclarationProps } from "#/capabilities/shared/media-schemas.ts";
import { CommonNode } from "#/kernel/document.ts";
import type { ResourceSource } from "#/kernel/resource-source.ts";

export type VideoSource = ResourceSource;
export type { VideoDeclarationProps };
export type VideoNode = CommonNode<
  "video",
  VideoDeclarationProps,
  NonNullable<VideoDeclarationProps["style"]>
>;

/** Creates an editable native video declaration without loading the video capability. */
export function createVideoNode(props: VideoDeclarationProps): VideoNode {
  return new CommonNode("video", "video", props);
}
