import type {
  DeckProps as CoreDeckProps,
  InferPlaceholderMap,
  PlaceholderMap,
  SlideLayoutBinding,
  SlideLayoutProps as CoreSlideLayoutProps,
  SlideLayoutSource,
  SlideMasterProps as CoreSlideMasterProps,
  SlidePropsBase,
} from "@pptxdk/core/document";
import type { SectionProps as CoreSectionProps } from "@pptxdk/core/kernel";
import {
  CommonNode,
  RichTextContainer,
  createDeckNode,
  createSectionNode,
  createSlideLayoutNode,
  createSlideMasterNode,
  createSlideNode,
} from "@pptxdk/core/kernel";
import { hostNodeCreator, type DocumentNodeCreator } from "@pptxdk/core/kernel";
import {
  cloneElement,
  createElement,
  isValidElement,
  type ReactNode,
} from "react";

import type { JsxPlaceholders } from "#/author/placeholder-fills.ts";
import { Mount, createPlaceholderMount } from "#/mount.ts";

export type ElementProps = {
  readonly children?: ReactNode;
};

/** Props for the root `<Deck>` component; canvas `width` and `height` are in CSS pixels (`1280 × 720` default). */
export type DeckProps = CoreDeckProps & ElementProps;
export type SlideMasterProps = CoreSlideMasterProps & ElementProps;
export type SlideLayoutProps<P extends PlaceholderMap = PlaceholderMap> =
  CoreSlideLayoutProps<P> & ElementProps;
export type SlideProps<
  L extends SlideLayoutSource | undefined = SlideLayoutSource | undefined,
> = SlidePropsBase &
  ElementProps &
  SlideLayoutBinding<
    L,
    JsxPlaceholders<InferPlaceholderMap<Exclude<L, undefined>>>
  >;
/** Props for `<Section>`, grouping contiguous child `<Slide>` elements into a native `p14:sectionLst` section. */
export type SectionProps = CoreSectionProps & ElementProps;

const inlineTextMarker = Symbol.for("@pptxdk/text-inline-element");

function createPlaceholderTextNode(
  props: Readonly<Record<string, unknown>>,
): RichTextContainer {
  return new RichTextContainer("text", "text", props);
}

function isInlineTextElement(value: unknown): boolean {
  if (!isValidElement(value)) return false;
  if (typeof value.type === "function") {
    return inlineTextMarker in value.type;
  }
  return (
    value.type === "paragraph" ||
    value.type === "span" ||
    value.type === "sup" ||
    value.type === "sub" ||
    value.type === "slide-number" ||
    value.type === "date-time"
  );
}

function isInlineTextNode(node: CommonNode): boolean {
  return (
    node.type === "paragraph" ||
    node.type === "span" ||
    node.type === "sup" ||
    node.type === "sub" ||
    node.type === "slide-number" ||
    node.type === "date-time"
  );
}

function expandPlaceholderEntry(key: string, value: unknown): ReactNode {
  if (value === undefined) return null;
  if (value instanceof CommonNode) {
    if (isInlineTextNode(value)) {
      return createElement(
        "text",
        {
          key: `__ph_${key}`,
          placeholder: key,
          [hostNodeCreator]: createPlaceholderTextNode,
        },
        createElement(Mount, { node: value }),
      );
    }
    return createPlaceholderMount(key, value);
  }
  if (Array.isArray(value)) {
    const mapped = value.map((item, index) =>
      item instanceof CommonNode
        ? createElement(Mount, { key: `__ph_${key}_${index}`, node: item })
        : (item as ReactNode),
    );
    return createElement(
      "text",
      {
        key: `__ph_${key}`,
        placeholder: key,
        [hostNodeCreator]: createPlaceholderTextNode,
      },
      ...mapped,
    );
  }
  if (typeof value === "string" || isInlineTextElement(value)) {
    return createElement(
      "text",
      {
        key: `__ph_${key}`,
        placeholder: key,
        [hostNodeCreator]: createPlaceholderTextNode,
      },
      value as ReactNode,
    );
  }
  if (isValidElement(value)) {
    const existingProps = value.props as Record<string, unknown>;
    return cloneElement(value, {
      ...(value.key === null ? { key: `__ph_${key}` } : {}),
      placeholder: key,
    } as typeof existingProps);
  }
  return null;
}

function hostElement<P extends ElementProps>(
  type: string,
  create: DocumentNodeCreator<P>,
) {
  return function HostElement(props: P): ReactNode {
    return createElement(
      type,
      { ...props, [hostNodeCreator]: create },
      props.children,
    );
  };
}

export const Deck = hostElement<DeckProps>("deck", createDeckNode);
export const SlideMaster = hostElement<SlideMasterProps>(
  "slide-master",
  createSlideMasterNode,
);
export const SlideLayout = hostElement<SlideLayoutProps>(
  "slide-layout",
  createSlideLayoutNode,
);

export function Slide<
  const L extends SlideLayoutSource | undefined = undefined,
>(props: SlideProps<L>): ReactNode {
  const { placeholders, children, ...rest } = props;
  if (placeholders === undefined) {
    return createElement(
      "slide",
      { ...rest, [hostNodeCreator]: createSlideNode },
      children,
    );
  }
  const entries = Object.entries(placeholders).filter(
    ([, value]) => value !== undefined,
  );
  const keepEmpty = props.layout === undefined && entries.length === 0;
  const placeholderChildren = entries.map(([key, value]) =>
    expandPlaceholderEntry(key, value),
  );
  return createElement(
    "slide",
    {
      ...(keepEmpty ? { ...rest, placeholders } : rest),
      [hostNodeCreator]: createSlideNode,
    },
    ...placeholderChildren,
    children,
  );
}

export const Section = hostElement<SectionProps>("section", createSectionNode);
