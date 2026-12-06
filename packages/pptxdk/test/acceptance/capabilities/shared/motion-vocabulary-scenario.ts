import assert from "node:assert/strict";

import {
  appear,
  breathe,
  collapse,
  defineSlideLayout,
  disappear,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
  repeat,
  spin,
  spinIn,
  spinOut,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "@officedk/pptxdk";
import {
  chart,
  deck,
  paragraph,
  shape,
  slide,
  slideLayout,
  slideMaster,
  span,
  text,
  type OwnerMotion,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import {
  Chart,
  Deck,
  Shape,
  Slide,
  SlideLayout,
  SlideMaster,
  Text,
} from "../../adapters.ts";

const textGranularities = ["paragraph", "word", "letter"] as const;
const chartGranularities = [
  "series",
  "category",
  "seriesElements",
  "categoryElements",
] as const;

const presetFactories = {
  appear: () => appear(),
  fade: () => fade(),
  wipe: () => wipe({ from: "bottom" }),
  zoom: () => zoom(),
  fly: () => fly({ from: "left" }),
  floatUp: () => floatUp(),
  floatDown: () => floatDown(),
  spinIn: () => spinIn(),
  stretch: () => stretch(),
  spin: () => spin({ by: "paragraph" }),
  breathe: () => breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
  fillColor: () => fillColor({ from: "#111827", to: "#2563EB" }),
  collapse: () => collapse(),
  disappear: () => disappear(),
  flyOut: () => flyOut({ from: "right" }),
  spinOut: () => spinOut(),
  zoomOut: () => zoomOut(),
  floatOut: () => floatOut(),
  wipeOut: () => wipeOut({ from: "top" }),
} as const;

function ownerMotion(): OwnerMotion {
  return {
    steps: [
      {
        trigger: "click",
        effects: [
          ...(
            [
              "paragraph",
              "word",
              "letter",
              "series",
              "category",
              "seriesElements",
              "categoryElements",
            ] as const
          ).map((by) => ({
            target: { placeholder: "title" as const },
            effect: fade({ by }),
          })),
          ...(
            [
              "paragraph",
              "word",
              "letter",
              "series",
              "category",
              "seriesElements",
              "categoryElements",
            ] as const
          ).map((by) => ({
            target: { placeholder: "title" as const },
            effect: spin({ by }),
          })),
          ...Object.values(presetFactories).map((create) => ({
            target: { placeholder: "title" as const },
            effect: create(),
          })),
        ],
      },
      {
        trigger: "auto",
        effects: [
          {
            target: { placeholder: "title" },
            effect: repeat(spin({ by: "paragraph" }), 2),
          },
          {
            target: { placeholder: "title" },
            effect: repeat(
              breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
              2,
            ),
          },
        ],
      },
    ],
  };
}

const layout = defineSlideLayout({
  id: "motion-vocabulary-layout",
  name: "Motion Vocabulary Layout",
  type: "title",
  preserve: true,
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 200,
        height: 40,
      },
    },
  },
});

function frame(index: number) {
  return {
    position: "absolute" as const,
    left: 8 + (index % 6) * 90,
    top: 8 + Math.floor(index / 6) * 40,
    width: 80,
    height: 30,
    background: "#2563EB" as const,
  };
}

function textNode(
  id: string,
  index: number,
  by: (typeof textGranularities)[number],
) {
  return text(undefined, {
    id,
    style: { ...frame(index), height: 40 },
    emphasis: spin({ by }),
    exit: fadeOut({ by }),
  }).append(
    paragraph(undefined, { id: `${id}-p` }).append(
      span("Motion text", { id: `${id}-span` }),
    ),
    paragraph(undefined, { id: `${id}-p2` }).append(
      span("Second paragraph", { id: `${id}-span2` }),
    ),
  );
}

function chartNode(
  id: string,
  index: number,
  by: (typeof chartGranularities)[number],
) {
  return chart({
    id,
    style: {
      position: "absolute",
      left: 8 + (index % 6) * 90,
      top: 8 + Math.floor(index / 6) * 40,
      width: 80,
      height: 40,
    },
    emphasis: spin({ by }),
    exit: fadeOut({ by }),
    groups: [
      {
        kind: "column",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [{ name: "S", values: [1, 2] }],
      },
    ],
  });
}

function document() {
  const deckNode = deck({ width: 640, height: 360 }).append(
    slideMaster({
      id: "motion-vocabulary-master",
      name: "Motion Vocabulary Master",
      motion: ownerMotion(),
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 200,
            height: 40,
          },
        },
      },
    }).append(slideLayout(layout)),
  );
  const textNodes = textGranularities.map((by, index) =>
    textNode(`motion-text-by-${by}`, index, by),
  );
  const chartNodes = chartGranularities.map((by, index) =>
    chartNode(`motion-chart-by-${by}`, index + 3, by),
  );
  deckNode.append(
    slide({ id: "motion-vocabulary" }).append(
      ...textNodes,
      ...chartNodes,
      shape({
        id: "motion-shape-exit",
        style: frame(9),
        exit: wipeOut({ from: "bottom" }),
      }),
      shape({
        id: "motion-repeated-emphasis-from",
        style: frame(10),
        emphasis: {
          type: "stepped-effect",
          step: 1,
          effect: {
            type: "repeated-effect",
            count: 2,
            effect: spin({ from: 0 }),
          },
        },
      }),
      shape({
        id: "motion-array-emphasis-from",
        style: frame(11),
        emphasis: [
          {
            type: "stepped-effect",
            step: 1,
            effect: {
              type: "repeated-effect",
              count: 2,
              effect: spin({ from: 0 }),
            },
          },
        ],
      }),
    ),
  );
  return deckNode;
}

function reactDocument() {
  return createElement(
    Deck,
    { width: 640, height: 360 },
    createElement(
      SlideMaster,
      {
        id: "motion-vocabulary-master",
        name: "Motion Vocabulary Master",
        motion: ownerMotion(),
        placeholders: {
          title: {
            type: "title",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 200,
              height: 40,
            },
          },
        },
      },
      createElement(SlideLayout, { layout }),
    ),
    createElement(
      Slide,
      { id: "motion-vocabulary" },
      ...textGranularities.map((by, index) =>
        createElement(
          Text,
          {
            key: `text-${by}`,
            id: `motion-text-by-${by}`,
            style: { ...frame(index), height: 40 },
          },
          "Motion text",
          createElement("br", { key: "br" }),
          "Second paragraph",
        ),
      ),
      ...chartGranularities.map((by, index) =>
        createElement(Chart, {
          key: `chart-${by}`,
          id: `motion-chart-by-${by}`,
          style: {
            position: "absolute",
            left: 8 + ((index + 3) % 6) * 90,
            top: 8 + Math.floor((index + 3) / 6) * 40,
            width: 80,
            height: 40,
          },
          emphasis: spin({ by }),
          exit: fadeOut({ by }),
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "B"] },
              series: [{ name: "S", values: [1, 2] }],
            },
          ],
        }),
      ),
      createElement(Shape, {
        id: "motion-shape-exit",
        style: frame(9),
        exit: wipeOut({ from: "bottom" }),
      }),
      createElement(Shape, {
        id: "motion-repeated-emphasis-from",
        style: frame(10),
        emphasis: {
          type: "repeated-effect",
          count: 2,
          effect: spin({ from: 0 }),
        },
      }),
    ),
  );
}

export const motionVocabularyScenario: CapabilityScenario = {
  id: "motion-vocabulary",
  capability: "motion",
  description:
    "Effect granularity, repeated emphasis branches, direction options, and owner motion presets.",
  visualCheckpoints: ["Motion vocabulary slides render without errors."],
  nativeCheckpoints: [
    "Each timing tree remains editable in the animation pane.",
  ],
  jsx: reactDocument,
  document,
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
  },
};
