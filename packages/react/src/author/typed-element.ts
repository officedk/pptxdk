import type { ReactElement } from "react";

declare const elementKindBrand: unique symbol;

/**
 * Distinguishes native capability categories when an element retains its component return type.
 * The resolver checks placeholder roles for JSX expressions, whose types lose this brand.
 */
export interface TypedElement<Kind extends string> extends ReactElement {
  readonly [elementKindBrand]: (kind: Kind) => Kind;
}

/** React JSX expressions lose their component's declared return brand. */
export type UnbrandedElement = ReactElement & {
  readonly [elementKindBrand]?: never;
};
