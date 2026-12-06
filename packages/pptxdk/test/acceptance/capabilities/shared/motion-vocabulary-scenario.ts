import assert from "node:assert/strict";

import {
  after,
  appear,
  breathe,
  collapse,
  createMotionScopeHandle,
  defineSlideLayout,
  defineTheme,
  disappear,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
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
  type CommonNode,
} from "@officedk/pptxdk";
import {
  box,
  cell,
  chart,
  deck,
  group,
  image,
  line,
  motionScope,
  paragraph,
  row,
  shape,
  slide,
  slideLayout,
  slideMaster,
  span,
  table,
  text,
  type MotionProps,
  type OwnerMotion,
} from "@officedk/pptxdk/vanilla";
import { createElement, type ReactElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import {
  Box,
  Cell,
  Chart,
  Deck,
  Group,
  Image,
  Line,
  MotionScope,
  P,
  Row,
  Shape,
  Slide,
  SlideLayout,
  SlideMaster,
  Span,
  Table,
  Text,
} from "../../adapters.ts";
import { authorItalicFont } from "../author-value-variants.ts";

const png = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
);

const motionTheme = defineTheme({
  name: "Motion Vocabulary Theme",
  fonts: {
    major: authorItalicFont,
    minor: authorItalicFont,
    majorEastAsian: authorItalicFont,
    minorEastAsian: authorItalicFont,
  },
});

const directions = ["left", "right", "top", "bottom"] as const;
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
  spin: () => spin({ by: 360 }),
  breathe: () => breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
  fillColor: () => fillColor({ from: "#111827", to: "#2563EB" }),
  collapse: () => collapse(),
  disappear: () => disappear(),
  fadeOut: () => fadeOut(),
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
          ...directions.map((from) => ({
            target: { placeholder: "title" as const },
            effect: fly({ from }),
          })),
          ...directions.map((from) => ({
            target: { placeholder: "title" as const },
            effect: wipeOut({ from }),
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
            effect: repeat(spin({ from: 0 }), 2),
          },
          {
            target: { placeholder: "title" },
            effect: repeat(
              breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
              "forever",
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
});

function frame(index: number) {
  return {
    position: "absolute" as const,
    left: 8 + (index % 12) * 104,
    top: 8 + Math.floor(index / 12) * 44,
    width: 96,
    height: 36,
  };
}

const commonMotionBundles: readonly MotionProps[] = [
  ...directions.map((from) => ({
    enter: onStep(1, fly({ from })),
    exit: onStep(1, flyOut({ from })),
  })),
  ...directions.map((from) => ({
    enter: wipe({ from }),
    exit: wipeOut({ from }),
  })),
  {
    enter: appear(),
    emphasis: spin(),
    exit: disappear(),
  },
  {
    enter: fade(),
    emphasis: onStep(1, repeat(spin({ from: 0 }), 2)),
    exit: fadeOut(),
  },
  {
    enter: floatUp(),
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
    exit: zoomOut(),
  },
  {
    enter: zoom(),
  },
];

type HostKind =
  | "shape"
  | "box"
  | "line"
  | "group"
  | "image"
  | "table"
  | "chart"
  | "text"
  | "paragraph";

const simpleChartGroups = [
  {
    kind: "column" as const,
    data: { kind: "shared-categories" as const, categories: ["A", "B"] },
    series: [{ name: "S", values: [1, 2] }],
  },
];

function renderVanillaHost(
  kind: HostKind,
  id: string,
  slot: number,
  motion: MotionProps,
): CommonNode {
  const rect = frame(slot);
  switch (kind) {
    case "shape":
      return shape({
        id,
        style: { ...rect, background: "#2563EB" },
        ...motion,
      }).append(
        paragraph(undefined, { id: `${id}-p1` }).append(
          span("Alpha beta", { id: `${id}-s1` }),
        ),
        paragraph(undefined, { id: `${id}-p2` }).append(
          span("Gamma delta", { id: `${id}-s2` }),
        ),
      );
    case "box":
      return box({
        id,
        style: { ...rect, background: "#1D4ED8" },
        ...motion,
      }).append(
        shape({
          id: `${id}-child`,
          style: { width: 20, height: 12, background: "#93C5FD" },
        }),
      );
    case "line":
      return line({
        id,
        style: {
          position: "absolute",
          left: rect.left,
          top: rect.top,
          width: rect.width,
          height: rect.height,
        },
        stroke: { color: "#0F172A", width: 2 },
        ...motion,
      });
    case "group":
      return group({
        id,
        style: rect,
        ...motion,
      }).append(
        shape({
          id: `${id}-member`,
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 36,
            height: 20,
            background: "#0EA5E9",
          },
        }),
      );
    case "image":
      return image({
        id,
        src: png,
        style: rect,
        ...motion,
      });
    case "table":
      return table({
        id,
        columns: [48, 48],
        style: rect,
        ...motion,
      }).append(
        row({ id: `${id}-r`, style: { height: 24 } }).append(
          cell("A", { id: `${id}-c1` }),
          cell("B", { id: `${id}-c2` }),
        ),
      );
    case "chart":
      return chart({
        id,
        style: rect,
        groups: simpleChartGroups,
        ...motion,
      });
    case "text":
      return text(undefined, {
        id,
        style: rect,
        ...motion,
      }).append(
        paragraph(undefined, { id: `${id}-p1` }).append(
          span("Motion text", { id: `${id}-s1` }),
        ),
        paragraph(undefined, { id: `${id}-p2` }).append(
          span("Second line", { id: `${id}-s2` }),
        ),
      );
    case "paragraph":
      return text(undefined, {
        id: `${id}-host`,
        style: rect,
      }).append(
        paragraph(undefined, { id, ...motion }).append(
          span("Paragraph motion", { id: `${id}-s` }),
        ),
      );
  }
  throw new Error(`Unsupported motion host kind: ${String(kind)}`);
}

function renderReactHost(
  kind: HostKind,
  id: string,
  slot: number,
  motion: MotionProps,
): ReactElement {
  const rect = frame(slot);
  switch (kind) {
    case "shape":
      return createElement(
        Shape,
        {
          key: id,
          id,
          style: { ...rect, background: "#2563EB" },
          ...motion,
        },
        createElement(
          P,
          { id: `${id}-p1` },
          createElement(Span, { id: `${id}-s1` }, "Alpha beta"),
        ),
        createElement(
          P,
          { id: `${id}-p2` },
          createElement(Span, { id: `${id}-s2` }, "Gamma delta"),
        ),
      );
    case "box":
      return createElement(
        Box,
        {
          key: id,
          id,
          style: { ...rect, background: "#1D4ED8" },
          ...motion,
        },
        createElement(Shape, {
          id: `${id}-child`,
          style: { width: 20, height: 12, background: "#93C5FD" },
        }),
      );
    case "line":
      return createElement(Line, {
        key: id,
        id,
        style: {
          position: "absolute",
          left: rect.left,
          top: rect.top,
          width: rect.width,
          height: rect.height,
        },
        stroke: { color: "#0F172A", width: 2 },
        ...motion,
      });
    case "group":
      return createElement(
        Group,
        {
          key: id,
          id,
          style: rect,
          ...motion,
        },
        createElement(Shape, {
          id: `${id}-member`,
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 36,
            height: 20,
            background: "#0EA5E9",
          },
        }),
      );
    case "image":
      return createElement(Image, {
        key: id,
        id,
        src: png,
        style: rect,
        ...motion,
      });
    case "table":
      return createElement(
        Table,
        {
          key: id,
          id,
          columns: [48, 48],
          style: rect,
          ...motion,
        },
        createElement(
          Row,
          { id: `${id}-r`, style: { height: 24 } },
          createElement(Cell, { id: `${id}-c1` }, "A"),
          createElement(Cell, { id: `${id}-c2` }, "B"),
        ),
      );
    case "chart":
      return createElement(Chart, {
        key: id,
        id,
        style: rect,
        groups: simpleChartGroups,
        ...motion,
      });
    case "text":
      return createElement(
        Text,
        {
          key: id,
          id,
          style: rect,
          ...motion,
        },
        createElement(
          P,
          { id: `${id}-p1` },
          createElement(Span, { id: `${id}-s1` }, "Motion text"),
        ),
        createElement(
          P,
          { id: `${id}-p2` },
          createElement(Span, { id: `${id}-s2` }, "Second line"),
        ),
      );
    case "paragraph":
      return createElement(
        Text,
        {
          key: id,
          id: `${id}-host`,
          style: rect,
        },
        createElement(
          P,
          { id, ...motion },
          createElement(Span, { id: `${id}-s` }, "Paragraph motion"),
        ),
      );
  }
  throw new Error(`Unsupported motion host kind: ${String(kind)}`);
}

const allHosts: readonly HostKind[] = [
  "shape",
  "box",
  "line",
  "group",
  "image",
  "table",
  "chart",
  "text",
  "paragraph",
];

type HostSpec = {
  readonly kind: HostKind;
  readonly id: string;
  readonly motion: MotionProps;
};

function buildHostSpecs(): readonly HostSpec[] {
  const specs: HostSpec[] = [];
  for (const kind of allHosts) {
    for (const [index, motion] of commonMotionBundles.entries()) {
      specs.push({ kind, id: `mv-${kind}-common-${index}`, motion });
    }
  }
  for (const kind of ["shape", "text"] as const) {
    for (const by of textGranularities) {
      specs.push({
        kind,
        id: `mv-${kind}-by-${by}`,
        motion: {
          enter: fade({ by }),
          emphasis: spin({ by }),
          exit: fadeOut({ by }),
        },
      });
    }
  }
  for (const by of chartGranularities) {
    specs.push({
      kind: "chart",
      id: `mv-chart-by-${by}`,
      motion: {
        enter: fade({ by }),
        emphasis: spin({ by }),
        exit: fadeOut({ by }),
      },
    });
  }
  for (const kind of ["shape", "box"] as const) {
    specs.push({
      kind,
      id: `mv-${kind}-breathe-forever`,
      motion: {
        emphasis: repeat(
          breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
          "forever",
        ),
      },
    });
  }
  specs.push({
    kind: "shape",
    id: "mv-shape-fill-color",
    motion: {
      emphasis: fillColor({ from: "#111827", to: "#2563EB" }),
    },
  });
  return specs;
}

const hostSpecs = buildHostSpecs();
const hostsPerSlide = 36;

function chunkHostSlides(): readonly (readonly HostSpec[])[] {
  const slides: HostSpec[][] = [];
  for (let offset = 0; offset < hostSpecs.length; offset += hostsPerSlide) {
    slides.push(hostSpecs.slice(offset, offset + hostsPerSlide));
  }
  return slides;
}

const hostSlides = chunkHostSlides();

const leadScope = createMotionScopeHandle();
const followScope = createMotionScopeHandle();
const namedAnchor = leadScope.cue("anchor");

function timingVariantsFor(kind: HostKind): readonly MotionProps[] {
  const doneCue = followScope.cue(`done-${kind}`);
  return [
    { enter: fade(), startAt: leadScope.start, publishEnd: doneCue },
    { enter: fade(), startAt: leadScope.end },
    { enter: fade(), startAt: namedAnchor },
    { enter: fade(), startAt: after(leadScope.start, 120) },
  ];
}

function document(): CommonNode {
  const deckNode = deck({
    width: 1280,
    height: 720,
    theme: motionTheme,
  }).append(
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

  for (const [slideIndex, slideSpecs] of hostSlides.entries()) {
    deckNode.append(
      slide({ id: `motion-vocabulary-${slideIndex}` }).append(
        ...slideSpecs.map((spec, slot) =>
          renderVanillaHost(spec.kind, spec.id, slot, spec.motion),
        ),
      ),
    );
  }

  // Propagated Box default-enter granularities onto Text and Chart children.
  const propagatedSlide = slide({ id: "motion-vocabulary-box-propagation" });
  textGranularities.forEach((by, index) => {
    propagatedSlide.append(
      box({
        id: `mv-box-prop-text-${by}`,
        enter: fade({ by }),
        style: frame(index),
      }).append(
        text("Propagated words", {
          id: `mv-box-prop-text-child-${by}`,
          style: { width: 88, height: 28 },
        }),
      ),
    );
  });
  chartGranularities.forEach((by, index) => {
    propagatedSlide.append(
      box({
        id: `mv-box-prop-chart-${by}`,
        enter: fade({ by }),
        style: frame(index + 4),
      }).append(
        chart({
          id: `mv-box-prop-chart-child-${by}`,
          style: { width: 88, height: 32 },
          groups: simpleChartGroups,
        }),
      ),
    );
  });
  deckNode.append(propagatedSlide);

  // Choreography scope cues and startAt offsets across all 9 motion-bearing declarations.
  let slot = 0;
  const leadChild = shape({
    id: "mv-scope-anchor-publisher",
    style: { ...frame(slot++), background: "#2563EB" },
    enter: fade(),
    publishEnd: namedAnchor,
  });
  const scopedChildren: CommonNode[] = [];
  for (const kind of allHosts) {
    for (const [index, timing] of timingVariantsFor(kind).entries()) {
      scopedChildren.push(
        renderVanillaHost(kind, `mv-scope-${kind}-${index}`, slot++, timing),
      );
    }
  }
  deckNode.append(
    slide({ id: "motion-vocabulary-choreography" }).append(
      motionScope(leadScope).append(leadChild),
      motionScope(followScope).append(...scopedChildren),
    ),
  );

  return deckNode;
}

function reactDocument() {
  let slot = 0;
  const reactLeadChild = createElement(Shape, {
    key: "mv-scope-anchor-publisher",
    id: "mv-scope-anchor-publisher",
    style: { ...frame(slot++), background: "#2563EB" },
    enter: fade(),
    publishEnd: namedAnchor,
  });
  const reactScopedChildren: ReactElement[] = [];
  for (const kind of allHosts) {
    for (const [index, timing] of timingVariantsFor(kind).entries()) {
      reactScopedChildren.push(
        renderReactHost(kind, `mv-scope-${kind}-${index}`, slot++, timing),
      );
    }
  }

  return createElement(
    Deck,
    { width: 1280, height: 720, theme: motionTheme },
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
    ...hostSlides.map((slideSpecs, slideIndex) =>
      createElement(
        Slide,
        {
          key: `slide-${slideIndex}`,
          id: `motion-vocabulary-${slideIndex}`,
        },
        ...slideSpecs.map((spec, itemSlot) =>
          renderReactHost(spec.kind, spec.id, itemSlot, spec.motion),
        ),
      ),
    ),
    createElement(
      Slide,
      { id: "motion-vocabulary-box-propagation" },
      ...textGranularities.map((by, index) =>
        createElement(
          Box,
          {
            key: `prop-text-${by}`,
            id: `mv-box-prop-text-${by}`,
            enter: fade({ by }),
            style: frame(index),
          },
          createElement(
            Text,
            {
              id: `mv-box-prop-text-child-${by}`,
              style: { width: 88, height: 28 },
            },
            "Propagated words",
          ),
        ),
      ),
      ...chartGranularities.map((by, index) =>
        createElement(
          Box,
          {
            key: `prop-chart-${by}`,
            id: `mv-box-prop-chart-${by}`,
            enter: fade({ by }),
            style: frame(index + 4),
          },
          createElement(Chart, {
            id: `mv-box-prop-chart-child-${by}`,
            style: { width: 88, height: 32 },
            groups: simpleChartGroups,
          }),
        ),
      ),
    ),
    createElement(
      Slide,
      { id: "motion-vocabulary-choreography" },
      createElement(MotionScope, { scope: leadScope }, reactLeadChild),
      createElement(
        MotionScope,
        { scope: followScope },
        ...reactScopedChildren,
      ),
    ),
  );
}

export const motionVocabularyScenario: CapabilityScenario = {
  id: "motion-vocabulary",
  capability: "motion",
  description:
    "Effect granularity, repeated emphasis branches, direction options, scope cues, and owner motion presets across all motion-bearing declarations.",
  visualCheckpoints: ["Motion vocabulary slides render without errors."],
  nativeCheckpoints: [
    "Each timing tree remains editable in the animation pane.",
  ],
  jsx: reactDocument,
  document,
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, hostSlides.length + 2);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
    const animatedSlideCount = validation.slides.filter(
      (s) => (s.animations?.length ?? 0) > 0,
    ).length;
    assert.equal(animatedSlideCount, validation.slides.length);
  },
};
