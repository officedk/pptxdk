import {
  createParagraphNode,
  createDateTimeNode,
  createSlideNumberNode,
  createSpanNode,
  createSubNode,
  createSupNode,
  createTextNode,
  type ParagraphDeclarationProps,
  type DateTimeDeclarationProps,
  type SlideNumberDeclarationProps,
  type SpanDeclarationProps,
  type SubDeclarationProps,
  type SupDeclarationProps,
  type TextDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, type ReactNode } from "react";

import { motionElement } from "#/author/motion-elements.ts";
import type { TypedElement } from "#/author/typed-element.ts";

export type {
  ParagraphDeclarationProps,
  ShapeTextStyle,
  DateTimeDeclarationProps,
  SlideNumberDeclarationProps,
  SpanDeclarationProps,
  SubDeclarationProps,
  SupDeclarationProps,
  TextDeclarationProps,
} from "@pptxdk/core/document";

export type TextProps = TextDeclarationProps & {
  readonly children?: ReactNode;
};

export type ParagraphProps = ParagraphDeclarationProps & {
  readonly children?: ReactNode;
};

export type SpanProps = SpanDeclarationProps & {
  readonly children?: ReactNode;
};

export type SupProps = SupDeclarationProps & {
  readonly children?: ReactNode;
};

export type SubProps = SubDeclarationProps & {
  readonly children?: ReactNode;
};

export type SlideNumberProps = SlideNumberDeclarationProps;
export type DateTimeProps = DateTimeDeclarationProps;

export type { TypedElement } from "#/author/typed-element.ts";

/** Canvas text box containing paragraphs, inline content, or paragraph Steps. Numeric height fixes its region. Auto height uses font measurement. */
export function Text(props: TextProps): TypedElement<"text"> {
  return motionElement("text", {
    ...props,
    [hostNodeCreator]: createTextNode,
  }) as TypedElement<"text">;
}

/** Paragraph of inline text, runs, and fields. Use in Text, Shape, Cell, Notes, or a Step inside Text or Shape. Supports line spacing and lists. */
export function P(props: ParagraphProps): TypedElement<"paragraph"> {
  return createElement(
    "paragraph",
    { ...props, [hostNodeCreator]: createParagraphNode },
    props.children,
  ) as unknown as TypedElement<"paragraph">;
}

/** Styled inline run in a rich-text body, paragraph, or inline run. Accepts text, nested inline runs, and fields. */
export function Span(props: SpanProps): TypedElement<"span"> {
  return createElement(
    "span",
    { ...props, [hostNodeCreator]: createSpanNode },
    props.children,
  ) as unknown as TypedElement<"span">;
}

/** Superscript inline run (`baseline="30000"`) in a rich-text body, paragraph, or inline run. Accepts text, nested runs, and fields. */
export function Sup(props: SupProps): TypedElement<"sup"> {
  return createElement(
    "sup",
    { ...props, [hostNodeCreator]: createSupNode },
    props.children,
  ) as unknown as TypedElement<"sup">;
}

/** Subscript inline run (`baseline="-25000"`) in a rich-text body, paragraph, or inline run. Accepts text, nested runs, and fields. */
export function Sub(props: SubProps): TypedElement<"sub"> {
  return createElement(
    "sub",
    { ...props, [hostNodeCreator]: createSubNode },
    props.children,
  ) as unknown as TypedElement<"sub">;
}

/** Slide number field in a rich-text body, paragraph, or inline run. Takes no children. Presentation applications resolve its value. */
export function SlideNumber(
  props: SlideNumberProps,
): TypedElement<"slide-number"> {
  return createElement("slide-number", {
    ...props,
    [hostNodeCreator]: createSlideNumberNode,
  }) as unknown as TypedElement<"slide-number">;
}

/** Date/time field in a rich-text body, paragraph, or inline run. Takes no children. */
export function DateTime(props: DateTimeProps): TypedElement<"date-time"> {
  return createElement("date-time", {
    ...props,
    [hostNodeCreator]: createDateTimeNode,
  }) as unknown as TypedElement<"date-time">;
}

const inlineTextMarker = Symbol.for("@pptxdk/text-inline-element");
Object.defineProperty(P, inlineTextMarker, { value: true });
Object.defineProperty(Span, inlineTextMarker, { value: true });
Object.defineProperty(Sup, inlineTextMarker, { value: true });
Object.defineProperty(Sub, inlineTextMarker, { value: true });
Object.defineProperty(SlideNumber, inlineTextMarker, { value: true });
Object.defineProperty(DateTime, inlineTextMarker, { value: true });
