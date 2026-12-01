import {
  createCellNode,
  createRowNode,
  createTableNode,
  type CellDeclarationProps,
  type RowDeclarationProps,
  type TableDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, type ReactNode } from "react";

import { motionElement } from "#/author/motion-elements.ts";
import type { TypedElement } from "#/author/typed-element.ts";

export type { TypedElement } from "#/author/typed-element.ts";

export type TableProps = TableDeclarationProps & {
  readonly children?: ReactNode;
};

export type RowProps = RowDeclarationProps & {
  readonly children?: ReactNode;
};

export type CellProps = CellDeclarationProps & {
  readonly children?: ReactNode;
};

/** Native table on the canvas. Its direct children are Row elements. */
export function Table(props: TableProps): TypedElement<"table"> {
  return motionElement("table", {
    ...props,
    [hostNodeCreator]: createTableNode,
  }) as TypedElement<"table">;
}

/** Direct child of Table. Its Cells follow column order. Omitting height sizes the row to its measured content. */
export function Row(props: RowProps): ReactNode {
  return createElement(
    "row",
    { ...props, [hostNodeCreator]: createRowNode },
    props.children,
  );
}

/** Direct child of Row. Accepts strings, paragraphs, inline runs, and fields. Supports horizontal and vertical merge spans. */
export function Cell(props: CellProps): ReactNode {
  return createElement(
    "cell",
    { ...props, [hostNodeCreator]: createCellNode },
    props.children,
  );
}
