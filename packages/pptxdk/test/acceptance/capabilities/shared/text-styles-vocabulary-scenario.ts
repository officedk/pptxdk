import assert from "node:assert/strict";

import {
  defineSlideLayout,
  defineTheme,
  linearGradient,
  radialGradient,
  type CommonNode,
} from "@officedk/pptxdk";
import {
  deck,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import { Deck, Slide, SlideLayout, SlideMaster, Text } from "../../adapters.ts";
import {
  authorItalicFont,
  authorSchemeColors,
  authorStyleVariants,
  type AuthorStyleVariant,
} from "../author-value-variants.ts";

const vocabularyTheme = defineTheme({
  name: "Text Styles Vocabulary",
  fonts: {
    major: authorItalicFont,
    minor: authorItalicFont,
    majorEastAsian: authorItalicFont,
    minorEastAsian: authorItalicFont,
  },
});

const levelStyleKeys = new Set([
  "align",
  "color",
  "eastAsianFontFamily",
  "fontFamily",
  "fontSize",
  "fontStyle",
  "fontWeight",
  "lang",
  "letterSpacing",
  "lineHeight",
  "spacingAfter",
  "textDecoration",
  "textShadow",
  "textStroke",
  "textTransform",
  "textWrap",
  "verticalAlign",
  "list",
  "marginLeft",
  "indent",
]);

const levelVariants = [
  ...authorStyleVariants
    .map((variant) =>
      Object.fromEntries(
        Object.entries(variant).filter(([key]) => levelStyleKeys.has(key)),
      ),
    )
    .filter((variant) => Object.keys(variant).length > 0),
  ...authorSchemeColors.map((color) => ({
    textStroke: { style: "solid" as const, color, width: 1 },
  })),
  { eastAsianFontFamily: authorItalicFont },
  { list: { type: "bullet" as const, character: "•" } },
  {
    list: {
      type: "number" as const,
      style: "arabicPeriod" as const,
      startAt: 1,
    },
  },
];

function layoutFor(index: number) {
  return defineSlideLayout({
    id: `text-styles-layout-${index}`,
    name: `Text Styles Layout ${index}`,
    type: "obj",
    preserve: true,
  });
}

function document(): CommonNode {
  const layouts = levelVariants.map((_, index) => layoutFor(index));
  const deckNode = deck({ width: 640, height: 360, theme: vocabularyTheme });
  for (const [index, variant] of levelVariants.entries()) {
    deckNode.append(
      slideMaster({
        id: `text-styles-master-${index}`,
        name: `Text Styles Master ${index}`,
        textStyles: { bodyStyle: { 1: variant } },
      }).append(slideLayout(layouts[index])),
    );
  }
  deckNode.append(slide({ id: "text-styles-slide", layout: layouts[0]! }));
  return deckNode;
}

function reactDocument() {
  const layouts = levelVariants.map((_, index) => layoutFor(index));
  return createElement(
    Deck,
    { width: 640, height: 360, theme: vocabularyTheme },
    ...layouts.map((layout, index) =>
      createElement(
        SlideMaster,
        {
          key: `master-${index}`,
          id: `text-styles-master-${index}`,
          name: `Text Styles Master ${index}`,
          textStyles: { bodyStyle: { 1: levelVariants[index]! } },
        },
        createElement(SlideLayout, { layout }),
      ),
    ),
    createElement(Slide, { id: "text-styles-slide", layout: layouts[0]! }),
  );
}

export const textStylesVocabularyScenario: CapabilityScenario = {
  id: "text-styles-vocabulary",
  capability: "text",
  description:
    "Master text-style list levels exercising the complete paragraph and run style vocabulary.",
  visualCheckpoints: ["Master text style pages render without errors."],
  nativeCheckpoints: [
    "Each master text style remains editable in the outline.",
  ],
  jsx: reactDocument,
  document,
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.masters?.length, levelVariants.length);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
  },
};

const deckDefaultStyles: readonly AuthorStyleVariant[] = [
  {
    align: "left",
    color: authorSchemeColors[0],
    fontFamily: authorItalicFont,
    eastAsianFontFamily: "major",
    fontWeight: "normal",
    textDecoration: "none",
    textTransform: "none",
    textWrap: "normal",
    verticalAlign: "top",
    textStroke: { style: "solid", color: authorSchemeColors[1], width: 1 },
    textShadow: {
      color: authorSchemeColors[2],
      blur: 4,
      distance: 2,
      angle: 45,
    },
  },
  {
    align: "center",
    color: authorSchemeColors[3],
    fontFamily: authorItalicFont,
    eastAsianFontFamily: "minor",
    fontWeight: "bold",
    textDecoration: "underline",
    textTransform: "uppercase",
    textWrap: "nowrap",
    verticalAlign: "middle",
    textStroke: { style: "dotted", color: authorSchemeColors[4], width: 1 },
    textShadow: {
      color: authorSchemeColors[5],
      blur: 4,
      distance: 2,
      angle: 45,
    },
  },
  {
    align: "right",
    color: authorSchemeColors[6],
    fontFamily: authorItalicFont,
    eastAsianFontFamily: authorItalicFont,
    fontWeight: "normal",
    textDecoration: "line-through",
    textStroke: { style: "dashed", color: authorSchemeColors[7], width: 1 },
    textShadow: {
      color: authorSchemeColors[8],
      blur: 4,
      distance: 2,
      angle: 45,
    },
    verticalAlign: "bottom",
  },
  {
    align: "justify",
    color: authorSchemeColors[9],
    fontFamily: authorItalicFont,
    textShadow: "none",
    textStroke: { style: "solid", color: authorSchemeColors[10], width: 1 },
  },
  {
    color: linearGradient(90, "#2563EB", "#7C3AED"),
    fontFamily: authorItalicFont,
    textStroke: { style: "solid", color: authorSchemeColors[11], width: 1 },
    textShadow: {
      color: authorSchemeColors[12],
      blur: 4,
      distance: 2,
      angle: 45,
    },
  },
  {
    color: radialGradient("#F8FAFC", "#0F172A"),
    fontFamily: authorItalicFont,
    textStroke: { style: "solid", color: authorSchemeColors[13], width: 1 },
    textShadow: {
      color: authorSchemeColors[14],
      blur: 4,
      distance: 2,
      angle: 45,
    },
  },
  {
    color: authorSchemeColors[15],
    fontFamily: authorItalicFont,
    textStroke: "none",
  },
];

export const deckDefaultStyleScenarios: readonly CapabilityScenario[] =
  deckDefaultStyles.map((deckStyle, index) => ({
    id: `deck-default-text-style-${index}`,
    capability: "text",
    description: `Deck-level default text style inheritance variant ${index}.`,
    visualCheckpoints: [
      "Inherited deck text style renders without preview errors.",
    ],
    nativeCheckpoints: [
      "Deck text style propagates to slide text runs without diagnostics.",
    ],
    jsx() {
      return createElement(
        Deck,
        {
          width: 640,
          height: 360,
          theme: vocabularyTheme,
          style: deckStyle,
        },
        createElement(
          Slide,
          { id: `deck-style-slide-${index}` },
          createElement(
            Text,
            {
              id: `deck-style-text-${index}`,
              style: {
                position: "absolute",
                left: 24,
                top: 24,
                width: 240,
                height: 48,
              },
            },
            `Deck style ${index}`,
          ),
        ),
      );
    },
    document() {
      return deck({
        width: 640,
        height: 360,
        theme: vocabularyTheme,
        style: deckStyle,
      }).append(
        slide({ id: `deck-style-slide-${index}` }).append(
          text(`Deck style ${index}`, {
            id: `deck-style-text-${index}`,
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 240,
              height: 48,
            },
          }),
        ),
      );
    },
    assert({ validation, preview }) {
      assert.equal(validation.errors.length, 0);
      assert.deepEqual(preview.pages[0]?.errors, []);
      assert.equal(
        validation.slides[0]?.objects[0]?.text?.text,
        `Deck style ${index}`,
      );
    },
  }));
