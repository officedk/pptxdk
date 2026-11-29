import { z } from "zod";

import { xml10StringSchema } from "#/kernel/author-schemas.ts";
import {
  authorIdSchema,
  type AuthorId,
  type ScreenPoint,
} from "#/kernel/capability.ts";
import { CommonNode } from "#/kernel/document.ts";

export type CommentAuthorProps = {
  readonly id?: AuthorId | undefined;
  readonly author: string;
  /** Defaults to the uppercase first character of each whitespace-delimited word in the author name. */
  readonly initials?: string | undefined;
  /** Anchor in slide pixels. Defaults to a per-slide diagonal starting at (24, 24). */
  readonly position?: ScreenPoint | undefined;
  /** XML date-time string or Date. Omit to leave the timestamp unset. */
  readonly createdAt?: Date | string | undefined;
};

type CommentDeclarationProps = CommentAuthorProps & { readonly text: string };

export const commentUnitsPerPx = 6;

const commentCoordinateSchema = z.number().refine((value) => {
  const units = Math.round(value * commentUnitsPerPx);
  return units >= -2147483648 && units <= 2147483647;
});

// Legacy PowerPoint files may store local timestamps without a timezone.
const commentDateTimeSchema = z.iso
  .datetime({ offset: true, local: true })
  .refine((value) => /T\d{2}:\d{2}:\d{2}/u.test(value));

const commentTimestampSchema = z.union([
  z
    .date()
    .transform((value) => value.toISOString())
    .pipe(commentDateTimeSchema),
  commentDateTimeSchema,
]);

export const commentDeclarationPropsSchema = z.strictObject({
  id: authorIdSchema.optional(),
  author: xml10StringSchema.refine((value) => value.trim() !== ""),
  initials: xml10StringSchema.optional(),
  position: z
    .strictObject({ x: commentCoordinateSchema, y: commentCoordinateSchema })
    .optional(),
  createdAt: commentTimestampSchema.optional(),
  text: xml10StringSchema,
});

export type CommentNode = CommonNode<"comment", CommentDeclarationProps>;

export function createCommentNode(props: CommentDeclarationProps): CommentNode {
  return new CommonNode("comment", "comment", props, { pageAffiliated: true });
}

/** Attaches a plain-text review comment when appended directly to a slide. */
export function comment(props: CommentAuthorProps, text: string): CommentNode {
  return createCommentNode({ ...props, text });
}
