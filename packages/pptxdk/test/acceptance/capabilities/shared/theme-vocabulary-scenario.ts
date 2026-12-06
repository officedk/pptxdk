import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  defineSlideLayout,
  defineTheme,
  font,
  linearGradient,
  radialGradient,
  type ThemeInput,
} from "@officedk/pptxdk";
import {
  deck,
  shape,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import {
  Deck,
  Shape,
  Slide,
  SlideLayout,
  SlideMaster,
} from "../../adapters.ts";
import { authorSchemeColors } from "../author-value-variants.ts";

const regular = readFileSync(
  new URL("../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
);
const italic = readFileSync(
  new URL("../../../assets/fonts/Jost-400-Italic.ttf", import.meta.url),
);

const vocabularyFont = font("Jost*", [
  { weight: 400, style: "normal", data: regular },
  { weight: 400, style: "italic", data: italic },
]);

const gradientStops = [
  { position: 0, color: { color: "#2563EB" } },
  { position: 1, color: { color: "#7C3AED" } },
] as const;

const lineStyleVariants = [
  { align: "ctr" as const, cap: "rnd" as const, compound: "sng" as const },
  { align: "in" as const, cap: "sq" as const, compound: "dbl" as const },
  { cap: "flat" as const, compound: "thickThin" as const },
  { compound: "thinThick" as const },
  { compound: "tri" as const },
];

const baseTheme: ThemeInput = {
  colors: {
    dk1: "#111827",
    lt1: "#F8FAFC",
    dk2: "#1E293B",
    lt2: "#E2E8F0",
    accent1: "#2563EB",
    accent2: "#059669",
  },
  fonts: { major: vocabularyFont, minor: vocabularyFont },
  formatScheme: {
    fillStyles: [
      { kind: "none" },
      { kind: "solid", color: { color: "#2563EB" } },
      {
        kind: "gradient",
        stops: gradientStops,
        linear: { angle: 90 },
      },
      {
        kind: "gradient",
        stops: gradientStops,
        path: { shape: "circle" },
      },
    ],
    bgFillStyles: [
      { kind: "none" },
      {
        kind: "gradient",
        stops: gradientStops,
        path: { shape: "rect" },
      },
      {
        kind: "gradient",
        stops: gradientStops,
        path: { shape: "shape" },
      },
      {
        kind: "gradient",
        stops: gradientStops,
        linear: { angle: 45 },
      },
    ],
    lineStyles: lineStyleVariants,
    effectStyles: authorSchemeColors.map((color) => ({
      shadow: { color, blur: 4, distance: 2, angle: 45 },
    })),
  },
};

const theme = defineTheme(baseTheme);

const layout = defineSlideLayout({
  id: "theme-vocabulary-layout",
  name: "Theme Vocabulary Layout",
  type: "obj",
  preserve: true,
});

const themeOverride = {
  fonts: { major: vocabularyFont, minor: vocabularyFont },
  formatScheme: {
    effectStyles: authorSchemeColors.map((color) => ({
      shadow: { color, blur: 4, distance: 2, angle: 45 },
    })),
    fillStyles: [
      {
        kind: "gradient" as const,
        stops: gradientStops,
        linear: { angle: 90 },
      },
      {
        kind: "gradient" as const,
        stops: gradientStops,
        path: { shape: "rect" as const },
      },
    ],
  },
};

function document() {
  return deck({ width: 640, height: 360, theme }).append(
    slideMaster({
      id: "theme-vocabulary-master",
      name: "Theme Vocabulary Master",
    }).append(slideLayout(layout)),
    slide({ id: "theme-vocabulary-slide", layout }).append(
      shape({
        id: "theme-vocabulary-shape",
        geometry: "rect",
        style: {
          position: "absolute",
          left: 20,
          top: 20,
          width: 120,
          height: 80,
          background: linearGradient(90, "#2563EB", "#7C3AED"),
          border: {
            color: "#0F172A",
            width: 1,
            style: "solid",
          },
        },
      }),
    ),
    slide({
      id: "theme-override-slide",
      layout,
      themeOverride,
    }).append(
      shape({
        id: "theme-override-shape",
        geometry: "ellipse",
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 120,
          height: 80,
          background: radialGradient("#F8FAFC", "#0F172A"),
        },
      }),
    ),
  );
}

function reactDocument() {
  return createElement(
    Deck,
    { width: 640, height: 360, theme },
    createElement(
      SlideMaster,
      { id: "theme-vocabulary-master", name: "Theme Vocabulary Master" },
      createElement(SlideLayout, { layout }),
    ),
    createElement(
      Slide,
      { id: "theme-vocabulary-slide", layout },
      createElement(Shape, {
        id: "theme-vocabulary-shape",
        geometry: "rect",
        style: {
          position: "absolute",
          left: 20,
          top: 20,
          width: 120,
          height: 80,
          background: linearGradient(90, "#2563EB", "#7C3AED"),
          border: { color: "#0F172A", width: 1, style: "solid" },
        },
      }),
    ),
    createElement(
      Slide,
      { id: "theme-override-slide", layout, themeOverride },
      createElement(Shape, {
        id: "theme-override-shape",
        geometry: "ellipse",
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 120,
          height: 80,
          background: radialGradient("#F8FAFC", "#0F172A"),
        },
      }),
    ),
  );
}

export const themeVocabularyScenario: CapabilityScenario = {
  id: "theme-format-scheme-vocabulary",
  capability: "masters",
  description:
    "Native theme and themeOverride format schemes covering fill styles, line styles, effect styles, and font face styles.",
  visualCheckpoints: ["Theme vocabulary slides render without errors."],
  nativeCheckpoints: [
    "Each format scheme slot remains editable in the theme parts.",
  ],
  jsx: reactDocument,
  document,
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
  },
};
