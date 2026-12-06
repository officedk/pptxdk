import assert from "node:assert/strict";

import { defineSlideLayout } from "@officedk/pptxdk";
import { type SlideLayoutDefinition } from "@officedk/pptxdk";
import {
  deck,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import { footerStyleVariants } from "../../author-value-variants.ts";

const dateTimeFormats = [
  "datetime1",
  "datetime2",
  "datetime3",
  "datetime4",
  "datetime5",
  "datetime6",
  "datetime7",
  "datetime8",
  "datetime9",
  "datetime10",
  "datetime11",
  "datetime12",
  "datetime13",
  "datetimeFigureOut",
] as const;

const placeholderSizes = ["quarter", "half", "full"] as const;

const styleLayouts: readonly SlideLayoutDefinition[] = footerStyleVariants.map(
  (style, index) =>
    defineSlideLayout({
      id: `av-footer-style-${index}`,
      name: `Author Value Footer Style ${index}`,
      type: "blank",
      preserve: true,
      footerPlaceholders: {
        dateTime: {
          style,
          visible: false,
          format: dateTimeFormats[index % dateTimeFormats.length]!,
          size: placeholderSizes[index % 3],
        },
        footer: {
          style,
          visible: false,
          size: placeholderSizes[(index + 1) % 3],
        },
        slideNumber: {
          style,
          visible: false,
          size: placeholderSizes[(index + 2) % 3],
        },
      },
    }),
);

/**
 * Exercises the footer placeholder style vocabulary shared by master and layout metadata slots.
 */
export const footerStyleAuthorValueScenario: CapabilityScenario = {
  id: "footer-placeholder-author-value-styles",
  capability: "footer-placeholder",
  description:
    "Layout footer slots covering the shared footer placeholder style vocabulary.",
  visualCheckpoints: [
    "The footer coverage slide renders without preview errors.",
  ],
  nativeCheckpoints: [
    "Footer style variants are authored through regular layout footerPlaceholders declarations.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "av-footer-master", name: "Author Value Footer" },
        ...styleLayouts.map((layout) =>
          createElement(SlideLayout, { key: layout.id, layout }),
        ),
      ),
      createElement(Slide, {
        id: "av-footer-slide",
        layout: styleLayouts[0]!,
      }),
      ...footerStyleVariants.map((style, index) =>
        createElement(Slide, {
          key: `av-footer-style-slide-${index}`,
          id: `av-footer-style-slide-${index}`,
          layout: styleLayouts[index]!,
          dateTime: {
            visible: false,
            style,
            format: dateTimeFormats[index % dateTimeFormats.length]!,
            size: placeholderSizes[index % 3],
          },
          footer: {
            visible: false,
            style,
            text: `Footer ${index}`,
            size: placeholderSizes[(index + 1) % 3],
          },
          slideNumber: {
            visible: false,
            style,
            size: placeholderSizes[(index + 2) % 3],
          },
        }),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "av-footer-master",
        name: "Author Value Footer",
      }).append(...styleLayouts.map((layout) => slideLayout(layout))),
      slide({ id: "av-footer-slide", layout: styleLayouts[0]! }),
      ...footerStyleVariants.map((style, index) =>
        slide({
          id: `av-footer-style-slide-${index}`,
          layout: styleLayouts[index]!,
          dateTime: {
            visible: false,
            style,
            format: dateTimeFormats[index % dateTimeFormats.length]!,
            size: placeholderSizes[index % 3],
          },
          footer: {
            visible: false,
            style,
            text: `Footer ${index}`,
            size: placeholderSizes[(index + 1) % 3],
          },
          slideNumber: {
            visible: false,
            style,
            size: placeholderSizes[(index + 2) % 3],
          },
        }),
      ),
    );
  },
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
  },
};

function notesFormatScenario(
  format: (typeof dateTimeFormats)[number],
): CapabilityScenario {
  return {
    id: `footer-placeholder-notes-format-${format}`,
    capability: "footer-placeholder",
    description: `Notes header footer with native ${format} date field format.`,
    visualCheckpoints: ["The slide preview contains only its canvas objects."],
    nativeCheckpoints: [
      "The notes master date field uses the requested native format.",
    ],
    jsx() {
      return createElement(
        Deck,
        {
          width: 640,
          height: 360,
          notesHeaderFooter: { dateTime: { format } },
          handoutHeaderFooter: { dateTime: { format } },
        },
        createElement(Slide, { id: `notes-${format}` }),
      );
    },
    document() {
      return deck({
        width: 640,
        height: 360,
        notesHeaderFooter: { dateTime: { format } },
        handoutHeaderFooter: { dateTime: { format } },
      }).append(slide({ id: `notes-${format}` }));
    },
    assert({ validation }) {
      assert.equal(validation.errors.length, 0);
      assert.equal(validation.slides.length, 1);
    },
  };
}

export const footerAuthorValueScenarios: readonly CapabilityScenario[] = [
  footerStyleAuthorValueScenario,
  ...dateTimeFormats.map((format) => notesFormatScenario(format)),
];
