import type {
  ChartNode,
  DateTimeNode,
  ContentPlaceholderRole,
  ImageNode,
  VideoNode,
  ParagraphNode,
  PlaceholderFillKindForRole,
  PlaceholderMap,
  PlaceholderNode,
  SlideNumberNode,
  SpanNode,
  SubNode,
  SupNode,
  TableNode,
  TextNode,
} from "@pptxdk/core/document";

import type { TypedElement, UnbrandedElement } from "./typed-element.ts";

export type JsxTextPlaceholderValue =
  | string
  | UnbrandedElement
  | TypedElement<"text">
  | TypedElement<"paragraph">
  | TypedElement<"span">
  | TypedElement<"sup">
  | TypedElement<"sub">
  | TypedElement<"slide-number">
  | TypedElement<"date-time">
  | TextNode
  | ParagraphNode
  | SpanNode
  | SupNode
  | SubNode
  | SlideNumberNode
  | DateTimeNode
  | readonly (
      | string
      | UnbrandedElement
      | TypedElement<"paragraph">
      | TypedElement<"span">
      | TypedElement<"sup">
      | TypedElement<"sub">
      | TypedElement<"slide-number">
      | TypedElement<"date-time">
      | ParagraphNode
      | SpanNode
      | SupNode
      | SubNode
      | SlideNumberNode
      | DateTimeNode
    )[];

type JsxPlaceholderFillByKind = {
  readonly text: JsxTextPlaceholderValue;
  readonly "slide-number":
    | string
    | UnbrandedElement
    | TypedElement<"slide-number">
    | TypedElement<"text">
    | SlideNumberNode
    | TextNode;
  readonly video: UnbrandedElement | TypedElement<"video"> | VideoNode;
  readonly image: UnbrandedElement | TypedElement<"image"> | ImageNode;
  readonly table: UnbrandedElement | TypedElement<"table"> | TableNode;
  readonly chart: UnbrandedElement | TypedElement<"chart"> | ChartNode;
  readonly placeholder: TypedElement<"placeholder"> | PlaceholderNode;
};

type JsxPlaceholderFillByRole = {
  readonly [
    Role in ContentPlaceholderRole
  ]: JsxPlaceholderFillByKind[PlaceholderFillKindForRole<Role>];
};

export type JsxPlaceholderFillForRole<Role extends ContentPlaceholderRole> =
  JsxPlaceholderFillByRole[Role];

/**
 * Slot values for a slide. Use `Placeholder({})` or `placeholder()` for an
 * unpopulated diagram or media slot, or bind a `<Placeholder>` child by name.
 */
export type JsxPlaceholders<P extends PlaceholderMap> = {
  readonly [K in keyof P]?: JsxPlaceholderFillForRole<P[K]["type"]>;
};
