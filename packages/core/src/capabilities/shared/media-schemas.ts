import { z } from "zod";

import { geometrySchema } from "#/capabilities/shared/geometry.ts";
import { optionalNameSchema } from "#/capabilities/shared/identity.ts";
import { morphKeySchema } from "#/capabilities/shared/morph-api.ts";
import {
  authorIdSchema,
  layoutStyleSchema,
  resourceSourceSchema,
  type LayoutStyle,
  type ResourceSource,
} from "#/kernel/capability.ts";
import type { MediaKind } from "#/kernel/pptx-read/media.ts";
import type { MediaTrim } from "#/kernel/types.ts";

import {
  imageAltSchema,
  imageCropInputSchema,
  imageFitSchema,
  imageStyleSchema,
  type ImageDeclarationProps,
  type ImageSource,
} from "./image-schemas.ts";

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

const trimTimeSchema = z.number().finite().nonnegative();

export const mediaTrimSchema: z.ZodType<MediaTrim> = z
  .strictObject({
    start: trimTimeSchema.optional(),
    end: z
      .union([
        trimTimeSchema,
        z.strictObject({ fromEnd: trimTimeSchema }).readonly(),
      ])
      .optional(),
  })
  .readonly()
  .refine(({ start, end }) => typeof end !== "number" || end > (start ?? 0), {
    message: "Media trim end must be greater than start",
    path: ["end"],
  });

export const mediaPlaybackPropsShape = {
  autoPlay: z.boolean().optional(),
  loop: z.boolean().optional(),
  muted: z.boolean().optional(),
  volume: z.number().finite().min(0).max(1).optional(),
  trim: mediaTrimSchema.optional(),
};

/** Standalone playback controls for an audio or video object. */
export type MediaPlaybackProps = {
  readonly autoPlay?: boolean | undefined;
  readonly loop?: boolean | undefined;
  readonly muted?: boolean | undefined;
  /** Volume from 0 to 1, defaulting to 0 when muted and otherwise 1. */
  readonly volume?: number | undefined;
  readonly trim?: MediaTrim | undefined;
};

export const mediaPlaybackPropsSchema: z.ZodType<MediaPlaybackProps> = z
  .strictObject(mediaPlaybackPropsShape)
  .readonly();

type CommonMediaProps = Pick<ImageDeclarationProps, "id" | "name" | "alt"> &
  MediaPlaybackProps & {
    readonly src: ResourceSource;
    readonly poster?: ImageSource | undefined;
  };

export type AudioDeclarationProps = CommonMediaProps & {
  readonly style?: LayoutStyle | undefined;
  /** Defaults to the value of autoPlay. */
  readonly hideDuringShow?: boolean | undefined;
};

export type VideoDeclarationProps = CommonMediaProps &
  Pick<
    ImageDeclarationProps,
    "placeholder" | "morphKey" | "geometry" | "style" | "fit" | "crop"
  >;

const commonMediaPropsShape = {
  id: authorIdSchema.optional(),
  name: optionalNameSchema.optional(),
  alt: imageAltSchema,
  src: resourceSourceSchema,
  poster: resourceSourceSchema.optional(),
  ...mediaPlaybackPropsShape,
};

export const audioDeclarationPropsObjectSchema = z.strictObject({
  ...commonMediaPropsShape,
  style: layoutStyleSchema.optional(),
  hideDuringShow: z.boolean().optional(),
});
const rawAudioDeclarationPropsSchema =
  audioDeclarationPropsObjectSchema.readonly();
export const audioDeclarationPropsSchema: z.ZodType<AudioDeclarationProps> =
  rawAudioDeclarationPropsSchema satisfies z.ZodType<
    AssertExact<
      AudioDeclarationProps,
      z.infer<typeof rawAudioDeclarationPropsSchema>
    > extends true
      ? AudioDeclarationProps
      : never
  >;

export const videoDeclarationPropsObjectSchema = z.strictObject({
  ...commonMediaPropsShape,
  placeholder: z.string().optional(),
  morphKey: morphKeySchema.optional(),
  geometry: geometrySchema.optional(),
  style: imageStyleSchema.optional(),
  fit: imageFitSchema.optional(),
  crop: imageCropInputSchema.optional(),
});
const rawVideoDeclarationPropsSchema =
  videoDeclarationPropsObjectSchema.readonly();
export const videoDeclarationPropsSchema: z.ZodType<VideoDeclarationProps> =
  rawVideoDeclarationPropsSchema satisfies z.ZodType<
    AssertExact<
      VideoDeclarationProps,
      z.infer<typeof rawVideoDeclarationPropsSchema>
    > extends true
      ? VideoDeclarationProps
      : never
  >;

const mediaAllowedPropSets: Readonly<Record<MediaKind, ReadonlySet<string>>> = {
  audio: new Set(Object.keys(audioDeclarationPropsObjectSchema.shape)),
  video: new Set(Object.keys(videoDeclarationPropsObjectSchema.shape)),
};

/** Whether a native audio or video declaration accepts the named author property. */
export function supportsMediaProperty(kind: MediaKind, name: string): boolean {
  return mediaAllowedPropSets[kind].has(name);
}

export type { MediaTrim };
