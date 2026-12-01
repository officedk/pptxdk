import {
  createNotesNode,
  type NotesDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, type ReactNode } from "react";

export type NotesProps = NotesDeclarationProps & {
  readonly children?: ReactNode;
};

/** Speaker notes directly under Slide. A slide accepts one Notes child containing paragraphs, inline runs, fields, or text. */
export function Notes(props: NotesProps): ReactNode {
  return createElement(
    "notes",
    { ...props, [hostNodeCreator]: createNotesNode },
    props.children,
  );
}
