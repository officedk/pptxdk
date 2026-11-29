import {
  createNotesNode,
  type NotesDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, type ReactNode } from "react";

export type NotesProps = NotesDeclarationProps & {
  readonly children?: ReactNode;
};

/** Declares one page's rich-text speaker notes; repeated declarations on a page are a build error. */
export function Notes(props: NotesProps): ReactNode {
  return createElement(
    "notes",
    { ...props, [hostNodeCreator]: createNotesNode },
    props.children,
  );
}
