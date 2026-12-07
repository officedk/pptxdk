import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { defineSlideLayout, defineTheme, font } from "@officedk/pptxdk";
import { type SlideLayoutDefinition } from "@officedk/pptxdk";
import {
  defaultColorMap,
  nativeColorSlots,
  slideLayoutTypeValues,
} from "@officedk/pptxdk";
import {
  type ColorMap,
  type FormatScheme,
  type ThemeOverride,
} from "@officedk/pptxdk";
import {
  deck,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";

type FormatFillStyle = NonNullable<FormatScheme["fillStyles"]>[number];
type FormatLineStyle = NonNullable<FormatScheme["lineStyles"]>[number];
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";

const italicFont = font("Author Value Italic", [
  {
    weight: 400,
    style: "normal",
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
  {
    weight: 400,
    style: "italic",
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Italic.ttf", import.meta.url),
    ),
  },
]);

const fillColors = [
  "phClr",
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "bg1",
  "tx1",
  "bg2",
  "tx2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

const fillStyles: readonly FormatFillStyle[] = [
  ...fillColors.map((color) => ({
    kind: "solid" as const,
    color: { color },
  })),
  { kind: "none" },
  {
    kind: "gradient",
    stops: [
      { position: 0, color: { color: "phClr" } },
      { position: 1, color: { color: "dk1", alpha: 0.5 } },
    ],
    path: { shape: "circle" },
  },
  {
    kind: "gradient",
    stops: [
      { position: 0, color: { color: "accent1" } },
      { position: 1, color: { color: "accent2" } },
    ],
    path: { shape: "rect" },
  },
  {
    kind: "gradient",
    stops: [
      { position: 0, color: { color: "bg1" } },
      { position: 1, color: { color: "tx1" } },
    ],
    path: { shape: "shape" },
  },
];

const lineStyles: readonly FormatLineStyle[] = [
  { cap: "flat", compound: "sng", align: "ctr" },
  { cap: "rnd", compound: "dbl", align: "in" },
  { cap: "sq", compound: "thickThin", align: "ctr" },
  { compound: "thinThick", fill: fillStyles[0] },
  { compound: "tri", fill: fillStyles[1] },
];

const themeShadowColors = fillColors.filter(
  (color): color is Exclude<(typeof fillColors)[number], "phClr"> =>
    color !== "phClr",
);

const formatScheme: FormatScheme = {
  name: "Author Value Format Scheme",
  fillStyles,
  bgFillStyles: fillStyles,
  lineStyles,
  effectStyles: themeShadowColors.map((color) => ({ shadow: { color } })),
};

const formatTheme = defineTheme({
  name: "Author Value Format Theme",
  formatScheme,
});

const masterTextStyles = {
  bodyStyle: {
    1: {
      color: {
        type: "linear-gradient" as const,
        angle: 90,
        stops: [
          { position: 0, color: "#112233" },
          { position: 1, color: "#2563EB" },
        ],
      },
      textStroke: { style: "solid" as const, color: "#1E293B", width: 1 },
      list: {
        type: "number" as const,
        style: "arabicPeriod" as const,
        startAt: 1,
      },
    },
    2: {
      color: {
        type: "radial-gradient" as const,
        stops: [
          { position: 0, color: "#0F766E" },
          { position: 1, color: "#38BDF8" },
        ],
      },
      textStroke: { style: "dashed" as const, color: "#0F766E", width: 1 },
    },
    3: {
      textStroke: { style: "dotted" as const, color: "#334155", width: 1 },
    },
  },
} as const;

const layoutTypeDefs: readonly SlideLayoutDefinition[] =
  slideLayoutTypeValues.map((type) =>
    defineSlideLayout({
      id: `av-layout-type-${type}`,
      name: `Author Value Layout ${type}`,
      type,
      preserve: true,
    }),
  );

const colorMapVariants: readonly ColorMap[] = nativeColorSlots.map((slot) => ({
  ...defaultColorMap,
  bg1: slot,
}));

const colorLayoutDefs: readonly SlideLayoutDefinition[] = colorMapVariants.map(
  (_, index) =>
    defineSlideLayout({
      id: `av-layout-color-${index}`,
      name: `Author Value Color ${index}`,
      type: "blank",
      preserve: true,
    }),
);

const fontOverride: ThemeOverride = {
  fonts: { major: italicFont },
};

const schemeOverride: ThemeOverride = { formatScheme };

const overrideLayoutDefs: readonly SlideLayoutDefinition[] = [
  defineSlideLayout({
    id: "av-layout-colormap-override",
    name: "Author Value Color Map Override",
    type: "blank",
    colorMapOverride: "master",
  }),
  defineSlideLayout({
    id: "av-layout-font-override",
    name: "Author Value Font Override",
    type: "blank",
    themeOverride: fontOverride,
  }),
  defineSlideLayout({
    id: "av-layout-format-override",
    name: "Author Value Format Override",
    type: "blank",
    themeOverride: schemeOverride,
  }),
];

/**
 * Exercises master author schema enumerations shared by every layout: layout types, native color
 * map slots, color map override identity, theme font overrides, and the format style matrix.
 */
export const mastersAuthorValueScenario: CapabilityScenario = {
  id: "masters-author-value-coverage",
  capability: "masters",
  description:
    "Dense master and layout coverage for layout types, color map slots, and theme override style matrices.",
  visualCheckpoints: [
    "The coverage slide renders an empty blank layout without preview errors.",
  ],
  nativeCheckpoints: [
    "Every layout type and color map target is authored through the regular SlideMaster and SlideLayout declaration path.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        {
          id: "av-master-types",
          name: "Author Value Types",
          preserve: true,
          placeholders: {
            hdr: {
              type: "hdr",
              size: "quarter",
              style: {
                position: "absolute",
                left: 20,
                top: 12,
                width: 160,
                height: 24,
              },
            },
          },
        },
        ...layoutTypeDefs.map((layout) =>
          createElement(SlideLayout, { key: layout.id, layout }),
        ),
      ),
      ...colorMapVariants.map((colorMap, index) =>
        createElement(
          SlideMaster,
          {
            id: `av-master-color-${index}`,
            name: `Author Value Color ${index}`,
            preserve: true,
            colorMap,
          },
          createElement(SlideLayout, {
            layout: colorLayoutDefs[index]!,
          }),
        ),
      ),
      createElement(
        SlideMaster,
        {
          id: "av-master-overrides",
          name: "Author Value Overrides",
          theme: formatTheme,
          textStyles: masterTextStyles,
        },
        ...overrideLayoutDefs.map((layout) =>
          createElement(SlideLayout, { key: layout.id, layout }),
        ),
      ),
      createElement(Slide, {
        id: "av-slide",
        layout: overrideLayoutDefs[0]!,
      }),
      createElement(Slide, {
        id: "av-slide-format",
        layout: overrideLayoutDefs[2]!,
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "av-master-types",
        name: "Author Value Types",
        preserve: true,
        placeholders: {
          hdr: {
            type: "hdr",
            size: "quarter",
            style: {
              position: "absolute",
              left: 20,
              top: 12,
              width: 160,
              height: 24,
            },
          },
        },
      }).append(...layoutTypeDefs.map((layout) => slideLayout(layout))),
      ...colorMapVariants.map((colorMap, index) =>
        slideMaster({
          id: `av-master-color-${index}`,
          name: `Author Value Color ${index}`,
          preserve: true,
          colorMap,
        }).append(slideLayout(colorLayoutDefs[index])),
      ),
      slideMaster({
        id: "av-master-overrides",
        name: "Author Value Overrides",
        theme: formatTheme,
        textStyles: masterTextStyles,
      }).append(...overrideLayoutDefs.map((layout) => slideLayout(layout))),
      slide({ id: "av-slide", layout: overrideLayoutDefs[0]! }),
      slide({ id: "av-slide-format", layout: overrideLayoutDefs[2]! }),
    );
  },
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.masters?.length, colorMapVariants.length + 2);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
  },
};
