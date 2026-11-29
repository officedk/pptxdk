import type {
  ImageCropInput,
  ImageDeclarationProps,
  ImageFit,
  ImageSource,
  ImageVisualStyle,
} from "#/capabilities/shared/image-schemas.ts";
import { imageVisualStyleKeys } from "#/capabilities/shared/image-schemas.ts";
import { CommonNode } from "#/kernel/document.ts";

export {
  imageVisualStyleKeys,
  type ImageCropInput,
  type ImageDeclarationProps,
  type ImageFit,
  type ImageSource,
  type ImageVisualStyle,
};

/** Creates the editable native image shared by the command factory and the Image JSX element. */
export function createImageNode(
  props: ImageDeclarationProps,
): CommonNode<
  "image",
  ImageDeclarationProps,
  NonNullable<ImageDeclarationProps["style"]>
> {
  return new CommonNode<
    "image",
    ImageDeclarationProps,
    NonNullable<ImageDeclarationProps["style"]>
  >("image", "image", props);
}
