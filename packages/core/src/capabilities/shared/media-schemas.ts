import { z } from "zod";

import type { MediaTrim } from "#/kernel/types.ts";

const trimTimeSchema = z.number().finite().nonnegative();

export const mediaTrimSchema: z.ZodType<MediaTrim> = z
  .strictObject({
    start: trimTimeSchema.optional(),
    end: trimTimeSchema.optional(),
  })
  .refine(
    ({ start, end }) => start === undefined || end === undefined || end > start,
    {
      message: "Media trim end must be greater than start",
      path: ["end"],
    },
  );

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

export type { MediaTrim };
