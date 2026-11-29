import { defineMediaCodegen } from "#/capabilities/shared/media-codegen.ts";
import {
  readMediaPicture,
  type ImportedMediaPicture,
} from "#/capabilities/shared/media-import.ts";
import { validateMediaPlacement } from "#/capabilities/shared/media-placement.ts";
import {
  bindMediaPicture,
  emitMediaPicture,
  type MediaPictureModel,
} from "#/capabilities/shared/media.ts";
import { paintImageModel } from "#/capabilities/shared/picture.ts";
import {
  CapabilityError,
  layoutStyleSchema,
  layoutStyleShape,
  type BoundObjectCapability,
  type ObjectCapabilityModule,
  type SealedCanvasMechanism,
} from "#/kernel/capability.ts";
import { defineCanvasMechanism } from "#/kernel/pptx-read/index.ts";
import { mediaPictureKind } from "#/kernel/pptx-read/media.ts";
import type { ResolvedAudio } from "#/kernel/types.ts";

import { createAudioNode } from "./audio-declaration.ts";
import {
  defaultAudioPoster,
  detectAudio,
  linkedAudioContentType,
} from "./audio-source.ts";

export type { AudioSource } from "./audio-declaration.ts";

const mediaOptions = {
  kind: "audio",
  defaultPoster: defaultAudioPoster,
  detectMedia: detectAudio,
} as const;

function importAudioNode({
  crop: _crop,
  geometry: _geometry,
  placeholder: _placeholder,
  style,
  ...props
}: ImportedMediaPicture) {
  const layout = Object.fromEntries(
    Object.entries(style ?? {}).filter(([key]) =>
      Object.hasOwn(layoutStyleShape, key),
    ),
  );
  return createAudioNode({
    ...props,
    ...(Object.keys(layout).length === 0
      ? {}
      : { style: layoutStyleSchema.parse(layout) }),
  });
}

const audioMechanism = defineCanvasMechanism({
  key: "audio",
  role: "canvas",
  emit: emitMediaPicture,
  paint(model: MediaPictureModel, context) {
    return model.hideDuringShow
      ? { svg: "" }
      : paintImageModel(model.picture, context);
  },
  import: {
    target: "shape-tree",
    localName: "pic",
    matches: (cursor) => mediaPictureKind(cursor.element) === "audio",
    read: (context) =>
      readMediaPicture(context, {
        ...mediaOptions,
        createNode: importAudioNode,
      }),
  },
});

function observeAudio({
  media,
  playback,
  hideDuringShow,
}: MediaPictureModel): ResolvedAudio {
  if (media.kind === "embedded") {
    const { contentType } = media.format;
    if (contentType === "video/mp4")
      throw new Error("Expected an audio content type");
    return Object.freeze({
      kind: "embedded",
      contentType,
      ...playback,
      hideDuringShow,
    });
  }
  const contentType = linkedAudioContentType(media.externalUrl);
  return Object.freeze({
    kind: "external",
    url: media.externalUrl,
    ...(contentType === undefined ? {} : { contentType }),
    ...playback,
    hideDuringShow,
  });
}

export const audioCapability: ObjectCapabilityModule<
  BoundObjectCapability,
  readonly [SealedCanvasMechanism<"audio">]
> = {
  declaration: "audio",
  codegen: defineMediaCodegen("audio", detectAudio),
  mechanisms: [audioMechanism] as const,
  validatePlacement: validateMediaPlacement,
  bind(input, context) {
    const parsed = layoutStyleSchema.optional().safeParse(input.props["style"]);
    if (!parsed.success) {
      throw new CapabilityError(
        "invalid-parameter",
        parsed.error.issues[0]?.message ?? "Invalid audio layout",
        undefined,
        { field: "style" },
      );
    }
    const style = parsed.data;
    // Audio defaults each dimension independently of the poster's aspect ratio.
    const withDefaultSize = {
      ...input,
      props: {
        ...input.props,
        style: {
          ...style,
          width: style?.width ?? 40,
          height: style?.height ?? 40,
        },
      },
    };
    return bindMediaPicture(withDefaultSize, context, {
      ...mediaOptions,
      resolve(model, picture) {
        const { image: _image, ...observation } = picture.observation;
        return {
          ...picture,
          observation: {
            ...observation,
            kind: "audio",
            audio: observeAudio(model),
          },
          extensions: ["p14"],
          emit: (emitContext) => audioMechanism.emit(model, emitContext),
          paint: (paintContext) => audioMechanism.paint(model, paintContext),
        };
      },
    });
  },
};
