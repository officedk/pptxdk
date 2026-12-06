import assert from "node:assert/strict";

import { defineSlideLayout, type CommonNode } from "@officedk/pptxdk";
import {
  deck,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../adapters.ts";
import {
  authorSchemeColors,
  authorStyleVariants,
} from "../author-value-variants.ts";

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
  const deckNode = deck({ width: 640, height: 360 });
  for (const [index, variant] of levelVariants.entries()) {
    deckNode.append(
      slideMaster({
        id: `text-styles-master-${index}`,
        name: `Text Styles Master ${index}`,
        textStyles: { bodyStyle: { 1: variant } },
      }).append(slideLayout(layouts[index]!)),
    );
  }
  deckNode.append(slide({ id: "text-styles-slide", layout: layouts[0]! }));
  return deckNode;
}

function reactDocument() {
  const layouts = levelVariants.map((_, index) => layoutFor(index));
  return createElement(
    Deck,
    { width: 640, height: 360 },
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
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
  },
};
