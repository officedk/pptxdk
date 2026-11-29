import {
  createCommentNode,
  type CommentAuthorProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, type ReactNode } from "react";

export type CommentProps = CommentAuthorProps & { readonly children: string };

/** Declares a plain-text review comment as a direct child of Slide. */
export function Comment({ children, ...props }: CommentProps): ReactNode {
  return createElement("comment", {
    ...props,
    // Preserve the string-only contract before React coerces numbers to host text.
    text: typeof children === "string" ? children : undefined,
    [hostNodeCreator]: createCommentNode,
  });
}
