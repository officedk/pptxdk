import { imageAllowedParameters } from "#/capabilities/shared/image-schemas.ts";
import {
  bindPicture,
  emitImageModel,
  paintImageModel,
  readImageSource,
} from "#/capabilities/shared/picture.ts";
import { compatiblePlaceholderRoles } from "#/capabilities/shared/placeholder-roles.ts";
import {
  CapabilityError,
  type BoundObjectCapability,
  type CapabilityInput,
  type CapabilityParseContext,
  type ObjectCapabilityModule,
  type SealedCanvasMechanism,
} from "#/kernel/capability.ts";
import { defineCanvasMechanism } from "#/kernel/pptx-read/index.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";

import { imageCodegen } from "./image-codegen.ts";
import {
  imageImportHandler,
  picturePlaceholderImportHandler,
} from "./image-import.ts";

export {
  readImage,
  type LoadedImage,
} from "#/capabilities/shared/image-decode.ts";
export {
  createImageNode,
  imageVisualStyleKeys,
  type ImageCropInput,
  type ImageDeclarationProps,
  type ImageFit,
  type ImageSource,
  type ImageVisualStyle,
} from "./image-declaration.ts";

/** Typed native canvas mechanism connecting emit, paint, and import for `image`. */
export const imageMechanism = defineCanvasMechanism({
  key: "image",
  role: "canvas",
  emit: emitImageModel,
  paint: paintImageModel,
  import: imageImportHandler,
});

/** Typed native canvas mechanism connecting emit, paint, and import for `picture-placeholder`. */
export const picturePlaceholderMechanism = defineCanvasMechanism({
  key: "picture-placeholder",
  role: "canvas",
  emit: emitImageModel,
  paint: paintImageModel,
  import: picturePlaceholderImportHandler,
});

/** Image module reads and validates formal resources, encapsulates bound state, and emits native picture objects. */
export const imageCapability: ObjectCapabilityModule<
  BoundObjectCapability,
  readonly [
    SealedCanvasMechanism<"image">,
    SealedCanvasMechanism<"picture-placeholder">,
  ]
> = {
  declaration: "image",
  codegen: imageCodegen,
  mechanisms: [imageMechanism, picturePlaceholderMechanism] as const,

  *bind(
    input: CapabilityInput,
    context: CapabilityParseContext,
  ): ResolveWork<BoundObjectCapability> {
    const placeholder = context.placeholder;
    if (placeholder !== undefined) {
      const role = placeholder.nativeRef.type;
      if (!compatiblePlaceholderRoles.image.has(role)) {
        throw new CapabilityError(
          "incompatible-placeholder-content",
          `Image cannot be bound to ${role} placeholder`,
        );
      }
    }
    const unknown = Object.keys(input.props).find(
      (key) => !imageAllowedParameters.includes(key),
    );
    if (unknown !== undefined) {
      throw new CapabilityError(
        "unknown-parameter",
        `Image contains unsupported parameter ${unknown}`,
      );
    }
    if (
      input.children.some(
        (child) => "props" in child || child.text.trim() !== "",
      )
    ) {
      throw new CapabilityError(
        "unsupported-children",
        "Image does not accept children",
      );
    }

    return yield* bindPicture(input, context, {
      label: "Image",
      readSource: () => readImageSource(input.props["src"]),
      resolve(model, picture) {
        const mechanism =
          placeholder === undefined
            ? imageMechanism
            : picturePlaceholderMechanism;
        return {
          ...picture,
          emit: (emitContext) => mechanism.emit(model, emitContext),
          paint: (paintContext) => mechanism.paint(model, paintContext),
        };
      },
    });
  },
};
