import { z } from "zod";

import type { MediaKind } from "#/kernel/pptx-read/media.ts";
import type { ResourceSource } from "#/kernel/resource-source.ts";
import type { LayoutStyle, MediaTrim } from "#/kernel/types.ts";

import type { ImageDeclarationProps, ImageSource } from "./image-schemas.ts";

const trimTimeSchema = z.number().finite().nonnegative();

export const mediaTrimSchema: z.ZodType<MediaTrim> = z
  .strictObject({
    start: trimTimeSchema.optional(),
    end: z
      .union([trimTimeSchema, z.strictObject({ fromEnd: trimTimeSchema })])
      .optional(),
  })
  .refine(({ start, end }) => typeof end !== "number" || end > (start ?? 0), {
    message: "Media trim end must be greater than start",
    path: ["end"],
  });

/** Checks the interval against a known duration after individual values are parsed. */
export function isMediaTrimWithinDuration(
  { start, end }: MediaTrim,
  duration: number,
): boolean {
  const endpoint =
    typeof end === "number" ? end : duration - (end?.fromEnd ?? 0);
  return (start ?? 0) < endpoint && endpoint <= duration;
}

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

export const mediaPlaybackPropsSchema: z.ZodType<MediaPlaybackProps> =
  z.strictObject(mediaPlaybackPropsShape);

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

const commonMediaProps = {
  id: true,
  name: true,
  alt: true,
  src: true,
  poster: true,
  ...mediaPlaybackPropsShape,
} satisfies Record<keyof CommonMediaProps, unknown>;

const mediaProps = {
  audio: {
    ...commonMediaProps,
    style: true,
    hideDuringShow: true,
  } satisfies Record<keyof AudioDeclarationProps, unknown>,
  video: {
    ...commonMediaProps,
    style: true,
    placeholder: true,
    morphKey: true,
    geometry: true,
    fit: true,
    crop: true,
  } satisfies Record<keyof VideoDeclarationProps, unknown>,
};

/** Whether a native audio or video declaration accepts the named author property. */
export function supportsMediaProperty(kind: MediaKind, name: string): boolean {
  return Object.hasOwn(mediaProps[kind], name);
}

export type { MediaTrim };
