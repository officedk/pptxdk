import assert from "node:assert/strict";

import {
  after,
  appear,
  breathe,
  collapse,
  createMotionScopeHandle,
  disappear,
  fade,
  fadeOut,
  fillColor,
  fly,
  flyOut,
  floatDown,
  floatOut,
  floatUp,
  onStep,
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
import { defineTheme } from "@officedk/pptxdk";
import {
  chart,
  dateTime,
  deck,
  motionScope,
  paragraph,
  shape,
  slide,
  text,
} from "@officedk/pptxdk/vanilla";
import { type TextAuthorProps } from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Chart,
  DateTime,
  Deck,
  MotionScope,
  P,
  Shape,
  Slide,
  Text,
} from "../../../adapters.ts";
import {
  authorItalicFont,
  authorStyleVariants,
} from "../../author-value-variants.ts";

const italicTheme = defineTheme({
  name: "Author Value Coverage",
  fonts: { major: authorItalicFont, minor: authorItalicFont },
});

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

type MotionProps = Pick<
  TextAuthorProps,
  "enter" | "emphasis" | "exit" | "startAt"
>;

const anchorScope = createMotionScopeHandle();

const motionVariants: readonly MotionProps[] = [
  ...["left", "right", "top", "bottom"].map((from) => ({
    enter: fly({ from: from as "left" | "right" | "top" | "bottom" }),
  })),
  ...["letter", "paragraph", "word"].map((by) => ({
    enter: fade({
      by: by as "letter" | "paragraph" | "word",
    }),
  })),
  {
    enter: appear(),
    exit: disappear(),
  },
  {
    enter: wipe(),
    exit: wipeOut(),
  },
  {
    enter: zoom(),
    exit: zoomOut(),
  },
  {
    enter: fly(),
    exit: flyOut(),
  },
  {
    enter: floatUp(),
    exit: floatOut(),
  },
  {
    enter: floatDown(),
    exit: collapse(),
  },
  {
    enter: spinIn(),
    exit: spinOut(),
  },
  {
    enter: stretch(),
    exit: fadeOut(),
  },
  {
    emphasis: spin(),
  },
  {
    emphasis: repeat(spin(), 2),
  },
  {
    emphasis: onStep(1, spin()),
  },
  {
    enter: fade(),
    startAt: anchorScope.start,
  },
  {
    enter: fade(),
    startAt: anchorScope.end,
  },
  {
    enter: fade(),
    startAt: anchorScope.cue("anchor"),
  },
  {
    enter: fade(),
    startAt: after(anchorScope.start, 250),
  },
];

const chartMotionProps = [
  "category",
  "categoryElements",
  "series",
  "seriesElements",
] as const;

const chartMotionNodes = chartMotionProps.map((by, index) => ({
  id: `av-chart-motion-${index}`,
  props: {
    id: `av-chart-motion-${index}`,
    enter: fade({ by }),
    groups: [
      {
        kind: "column" as const,
        axes: { category: "x", value: "y" },
        data: { kind: "shared-categories" as const, categories: ["A", "B"] },
        series: [{ name: "Values", values: [1, 2] }],
      },
    ],
    axes: {
      x: { kind: "category" as const, title: "Category" },
      y: { kind: "value" as const, title: "Value" },
    },
    style: {
      position: "absolute" as const,
      left: 600,
      top: 600,
      width: 200,
      height: 120,
    },
  },
}));

const shapeMotionNodes = [
  {
    id: "av-shape-breathe",
    emphasis: breathe({ period: 2, from: "#111827", to: "#F8FAFC" }),
  },
  {
    id: "av-shape-fill",
    emphasis: fillColor({ from: "#111827", to: "#F8FAFC" }),
  },
].map((motion) => ({
  ...motion,
  style: {
    position: "absolute" as const,
    left: 840,
    top: motion.id.endsWith("breathe") ? 560 : 600,
    width: 40,
    height: 40,
    background: "#1E293B",
  },
}));

const styleNodes = authorStyleVariants.map((style, index) => {
  const hasPosition = "position" in style;
  const hasInset = "inset" in style;
  return {
    id: `av-style-${index}`,
    style: {
      ...(hasPosition
        ? {}
        : hasInset
          ? { position: "relative" as const }
          : { position: "absolute" as const, left: 0, top: 0 }),
      width: 16,
      height: 16,
      fontSize: 6,
      ...style,
    },
  };
});

/**
 * Exercises text author schema enumerations that the behavioural text scenarios do not otherwise
 * need: shared style variants, every native date field format, hyperlink actions, and every text
 * animation declaration shape.
 */
export const textAuthorValueScenario: CapabilityScenario = {
  id: "text-author-value-coverage",
  capability: "text",
  description:
    "Dense text coverage page for author schema style, date format, hyperlink, and text animation values.",
  visualCheckpoints: [
    "Single coverage page renders without preview errors or missing font diagnostics.",
  ],
  nativeCheckpoints: [
    "All coverage values are authored through the regular Text and Paragraph declaration path.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 1280, height: 720, theme: italicTheme },
      createElement(
        Slide,
        { id: "author-values" },
        ...styleNodes.map(({ id, style }) =>
          createElement(Text, { key: id, id, style }, "x"),
        ),
        createElement(
          Text,
          {
            id: "av-font-size-px",
            style: {
              position: "absolute",
              left: 1000,
              top: 600,
              width: 80,
              height: 24,
              fontSize: "32px",
            },
          },
          "px",
        ),
        createElement(
          Text,
          {
            id: "av-font-size-pt",
            style: {
              position: "absolute",
              left: 1000,
              top: 630,
              width: 80,
              height: 24,
              fontSize: "32pt",
            },
          },
          "pt",
        ),
        createElement(
          Text,
          {
            id: "av-link",
            link: { action: "home" },
            style: {
              position: "absolute",
              left: 0,
              top: 640,
              width: 120,
              height: 24,
            },
          },
          "Home",
        ),
        createElement(
          Text,
          {
            id: "av-dates",
            style: {
              position: "absolute",
              left: 200,
              top: 640,
              width: 400,
              height: 48,
            },
          },
          ...dateTimeFormats.map((format, index) =>
            createElement(
              P,
              { key: format },
              index === 0 ? "" : " ",
              createElement(DateTime, { format }),
            ),
          ),
        ),
        createElement(MotionScope, {
          scope: anchorScope,
          publishEnd: anchorScope.cue("anchor"),
        }),
        ...motionVariants.map((motion, index) =>
          createElement(
            Text,
            {
              key: `motion-${index}`,
              id: `av-motion-${index}`,
              ...motion,
              style: {
                position: "absolute",
                left: 0,
                top: 656,
                width: 40,
                height: 16,
                fontSize: 6,
              },
            },
            `m${index}`,
          ),
        ),
        ...chartMotionNodes.map(({ props }) =>
          createElement(Chart, { key: props.id, ...props } as never),
        ),
        ...shapeMotionNodes.map((motion) =>
          createElement(Shape, { key: motion.id, ...motion } as never),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 1280, height: 720, theme: italicTheme }).append(
      slide({ id: "author-values" }).append(
        ...styleNodes.map(({ id, style }) => text("x", { id, style })),
        text("px", {
          id: "av-font-size-px",
          style: {
            position: "absolute",
            left: 1000,
            top: 600,
            width: 80,
            height: 24,
            fontSize: "32px",
          },
        }),
        text("pt", {
          id: "av-font-size-pt",
          style: {
            position: "absolute",
            left: 1000,
            top: 630,
            width: 80,
            height: 24,
            fontSize: "32pt",
          },
        }),
        text("Home", {
          id: "av-link",
          link: { action: "home" },
          style: {
            position: "absolute",
            left: 0,
            top: 640,
            width: 120,
            height: 24,
          },
        }),
        text(
          dateTimeFormats.map((format, index) =>
            paragraph(index === 0 ? "" : " ", dateTime({ format })),
          ),
          {
            id: "av-dates",
            style: {
              position: "absolute",
              left: 200,
              top: 640,
              width: 400,
              height: 48,
            },
          },
        ),
        motionScope(anchorScope, { publishEnd: anchorScope.cue("anchor") }),
        ...motionVariants.map((motion, index) =>
          text(`m${index}`, {
            id: `av-motion-${index}`,
            ...motion,
            style: {
              position: "absolute",
              left: 0,
              top: 656,
              width: 40,
              height: 16,
              fontSize: 6,
            },
          }),
        ),
        ...chartMotionNodes.map(({ props }) => chart(props as never)),
        ...shapeMotionNodes.map((motion) => shape(motion as never)),
      ),
    );
  },
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.deepEqual(preview.pages[0]?.errors, []);
    const objects = validation.slides[0]?.objects ?? [];
    assert.equal(
      objects.find((object) => object.text?.text === "px")?.text?.paragraphs[0]
        ?.runs[0]?.fontSizePt,
      24,
    );
    assert.equal(
      objects.find((object) => object.text?.text === "pt")?.text?.paragraphs[0]
        ?.runs[0]?.fontSizePt,
      32,
    );
  },
};
