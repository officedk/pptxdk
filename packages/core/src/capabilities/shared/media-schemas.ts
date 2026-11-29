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

export const mediaPlaybackPropsSchema = z.strictObject(mediaPlaybackPropsShape);

export type { MediaTrim };
export type MediaPlaybackProps = Readonly<
  Omit<z.infer<typeof mediaPlaybackPropsSchema>, "trim"> & {
    readonly trim?: MediaTrim | undefined;
  }
>;
