import { defineMediaCodegen } from "#/capabilities/shared/media-codegen.ts";
import { readMediaPicture } from "#/capabilities/shared/media-import.ts";
import { validateMediaPlacement } from "#/capabilities/shared/media-placement.ts";
import { supportsMediaProperty } from "#/capabilities/shared/media-schemas.ts";
import {
  bindMediaPicture,
  emitMediaPicture,
  mediaResourceObservation,
  type MediaPictureModel,
} from "#/capabilities/shared/media.ts";
import { paintImageModel } from "#/capabilities/shared/picture.ts";
import { isPlaceholderPicElement } from "#/capabilities/shared/placeholder-import.ts";
import type {
  BoundObjectCapability,
  ObjectCapabilityModule,
  SealedCanvasMechanism,
} from "#/kernel/capability.ts";
import {
  defineCanvasMechanism,
  type ShapeTreeImportHandler,
} from "#/kernel/pptx-read/index.ts";

import { createVideoNode } from "./video-declaration.ts";
import { defaultVideoPoster, detectVideo } from "./video-source.ts";

export type {
  MediaPlaybackProps,
  MediaTrim,
} from "#/capabilities/shared/media-schemas.ts";
export type { VideoSource } from "./video-declaration.ts";

const mediaOptions = {
  kind: "video",
  defaultPoster: defaultVideoPoster,
  detectMedia: detectVideo,
} as const;

function videoImportHandler(placeholder: boolean): ShapeTreeImportHandler {
  return {
    target: "shape-tree",
    localName: "pic",
    importsMorphName: supportsMediaProperty("video", "morphKey"),
    matches: (cursor, mediaKind) =>
      mediaKind === "video" && isPlaceholderPicElement(cursor) === placeholder,
    read: (context) =>
      readMediaPicture(context, {
        ...mediaOptions,
        createNode: createVideoNode,
      }),
  };
}

function paintVideo(
  model: MediaPictureModel,
  context: Parameters<typeof paintImageModel>[1],
) {
  return paintImageModel(model.picture, context);
}

const videoMechanism = defineCanvasMechanism({
  key: "video",
  role: "canvas",
  emit: emitMediaPicture,
  paint: paintVideo,
  import: videoImportHandler(false),
});
const videoPlaceholderMechanism = defineCanvasMechanism({
  key: "video-placeholder",
  role: "canvas",
  emit: emitMediaPicture,
  paint: paintVideo,
  import: videoImportHandler(true),
});

export const videoCapability: ObjectCapabilityModule<
  BoundObjectCapability,
  readonly [
    SealedCanvasMechanism<"video">,
    SealedCanvasMechanism<"video-placeholder">,
  ]
> = {
  declaration: "video",
  codegen: defineMediaCodegen("video", detectVideo),
  mechanisms: [videoMechanism, videoPlaceholderMechanism] as const,
  validatePlacement: validateMediaPlacement,
  bind(input, context) {
    return bindMediaPicture(input, context, {
      ...mediaOptions,
      resolve(model, picture) {
        const { image: _image, ...observation } = picture.observation;
        const mechanism =
          context.placeholder === undefined
            ? videoMechanism
            : videoPlaceholderMechanism;
        return {
          ...picture,
          observation: {
            ...observation,
            kind: "video",
            video: Object.freeze({
              contentType: "video/mp4",
              ...mediaResourceObservation(model.media),
              ...model.playback,
            }),
          },
          extensions: ["p14"],
          emit: (emitContext) => mechanism.emit(model, emitContext),
          paint: (paintContext) => mechanism.paint(model, paintContext),
        };
      },
    });
  },
};
