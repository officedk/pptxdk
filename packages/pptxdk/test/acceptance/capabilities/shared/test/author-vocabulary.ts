import { readFileSync } from "node:fs";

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
} from "@officedk/pptxdk";
import { font, linearGradient, radialGradient } from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk";
import {
  type BackgroundValue,
  type LayoutStyle,
  type SlideBackground,
  type TextStyle,
  type VisualStyle,
} from "@officedk/pptxdk";
import {
  box,
  chart,
  motionScope,
  shape,
  slide,
  text,
} from "@officedk/pptxdk/vanilla";
import { createElement, Fragment, type ReactNode } from "react";

import { encodePng } from "../../../../helpers/png.ts";
import {
  Box,
  Chart,
  MotionScope,
  Shape,
  Slide,
  Text,
} from "../../../adapters.ts";

/**
 * Shared authoring vocabulary used by capability scenarios to exercise values of the shared
 * style, text, visual, and motion schemas. The values are generic author inputs, so one page
 * built from layout and drawing objects can serve every declaration that embeds the same schema.
 */

const jostRegularBytes = readFileSync(
  new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
);

/** Font reference whose face list authors the italic face-style value. */
export const vocabularyItalicFont = font(
  "Vocabulary",
  [
    { weight: 400, data: jostRegularBytes },
    { weight: 400, style: "italic", data: jostRegularBytes },
  ],
  { substitute: true },
);

const pngImage = { width: 4, height: 4, data: new Uint8Array(4 * 4 * 4) };
pngImage.data.fill(255);
/** Small opaque PNG shared by image-background vocabulary nodes. */
export const vocabularyPng = encodePng(pngImage);

export const layoutFlexContainerFragments: readonly LayoutStyle[] = [
  {
    display: "flex",
    flexDirection: "row-reverse",
    flexWrap: "nowrap",
    justifyContent: "start",
    alignItems: "start",
    alignContent: "start",
  },
  {
    display: "flex",
    flexDirection: "column-reverse",
    justifyContent: "end",
    alignItems: "end",
    alignContent: "end",
  },
  {
    display: "flex",
    justifyContent: "flex-start",
    alignItems: "flex-start",
    alignContent: "flex-start",
  },
  {
    display: "flex",
    justifyContent: "flex-end",
    alignItems: "flex-end",
    alignContent: "flex-end",
  },
  {
    display: "flex",
    justifyContent: "space-around",
    alignContent: "center",
  },
  {
    display: "flex",
    justifyContent: "space-evenly",
    alignContent: "space-around",
  },
  { display: "flex", alignContent: "space-evenly" },
  { display: "flex", alignContent: "stretch" },
];

export const layoutGridContainerFragments: readonly LayoutStyle[] = [
  { display: "grid", gridTemplateColumns: "1fr 1fr", justifyItems: "start" },
  { display: "grid", gridTemplateColumns: "1fr 1fr", justifyItems: "end" },
  {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    justifyItems: "flex-start",
  },
  {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    justifyItems: "flex-end",
  },
  { display: "grid", gridTemplateColumns: "1fr 1fr", justifyItems: "center" },
  { display: "grid", gridTemplateColumns: "1fr 1fr", justifyItems: "stretch" },
];

export const layoutFlexChildFragments: readonly LayoutStyle[] = [
  { alignSelf: "auto" },
  { alignSelf: "start" },
  { alignSelf: "end" },
  { alignSelf: "flex-start" },
  { alignSelf: "flex-end" },
  { alignSelf: "stretch" },
  { alignSelf: "baseline" },
];

export const layoutGridChildFragments: readonly LayoutStyle[] = [
  { justifySelf: "auto" },
  { justifySelf: "start" },
  { justifySelf: "end" },
  { justifySelf: "flex-start" },
  { justifySelf: "flex-end" },
  { justifySelf: "stretch" },
];

export const layoutLeafFragments: readonly VocabularyVisualStyle[] = [
  { display: "block" },
  { display: "none" },
  { position: "static" },
  { position: "absolute", inset: "auto" },
];

export const textStyleFragments: readonly TextStyle[] = [
  { align: "left", fontWeight: "normal", textDecoration: "none" },
  { color: "accent3" },
  { color: "accent4" },
  { color: "accent5" },
  { color: "accent6" },
  { color: "bg1" },
  { color: "bg2" },
  { color: "folHlink" },
  { color: "hlink" },
  { color: "lt2" },
  { color: "tx1" },
  { color: "tx2" },
  { color: linearGradient(90, "#1D4ED8", "#0EA5E9") },
  { color: radialGradient("#FDE047", "#D97706") },
  { textShadow: "none", textTransform: "none", textWrap: "normal" },
  { textTransform: "uppercase", textWrap: "nowrap" },
  { textStroke: "none" },
  { textStroke: { color: "#0F172A", width: 1, style: "solid" } },
  { textStroke: { color: "#0F172A", width: 1, style: "dashed" } },
  { textStroke: { color: "#0F172A", width: 1, style: "dotted" } },
];

export const visualStyleFragments: readonly VisualStyle[] = [
  { background: "accent5" },
  { background: "accent6" },
  { background: "bg1" },
  { background: "bg2" },
  { background: "dk1" },
  { background: "dk2" },
  { background: "folHlink" },
  { background: "hlink" },
  { background: "none" },
  { background: "tx1" },
  { background: "tx2" },
  { background: { image: vocabularyPng, fit: "contain" } },
  { background: { image: vocabularyPng, fit: "cover" } },
  { background: { image: vocabularyPng, fit: "fill" } },
  { background: { image: vocabularyPng, position: "center" } },
  { background: { image: vocabularyPng, position: "top" } },
  { background: { image: vocabularyPng, position: "bottom" } },
  { background: { image: vocabularyPng, position: "left" } },
  { background: { image: vocabularyPng, position: "right" } },
  { background: { image: vocabularyPng, position: "top left" } },
  { background: { image: vocabularyPng, position: "top right" } },
  { background: { image: vocabularyPng, position: "bottom left" } },
  { background: { image: vocabularyPng, position: "bottom right" } },
  { border: "none" },
  { boxShadow: "none" },
];

type VocabularyBoxStyle = LayoutStyle & TextStyle & VisualStyle;

type VocabularyVisualStyle = LayoutStyle & VisualStyle;

export type VocabularyPage = {
  readonly id: string;
  readonly jsx: ReactNode;
  readonly document: CommonNode;
};

type VocabularyNode = {
  readonly id: string;
  readonly element: CommonNode;
  readonly jsx: ReactNode;
};

function page(pages: {
  readonly id: string;
  readonly nodes: readonly VocabularyNode[];
}): VocabularyPage {
  return {
    id: pages.id,
    jsx: createElement(
      Slide,
      { id: pages.id },
      ...pages.nodes.map((node, index) =>
        createElement(Fragment, { key: `${pages.id}-${index}` }, node.jsx),
      ),
    ),
    document: slide({ id: pages.id }).append(
      ...pages.nodes.map((node) => node.element),
    ),
  };
}

function boxNode(
  id: string,
  style: VocabularyBoxStyle,
  childColor: BackgroundValue,
): VocabularyNode {
  return {
    id,
    element: box({ id, style }).append(
      shape({
        id: `${id}-child`,
        style: { width: 8, height: 6, background: childColor },
      }),
    ),
    jsx: createElement(
      Box,
      { id, style },
      createElement(Shape, {
        id: `${id}-child`,
        style: { width: 8, height: 6, background: childColor },
      }),
    ),
  };
}

function shapeNode(
  id: string,
  style: TextStyle,
  label: string,
): VocabularyNode {
  return {
    id,
    element: shape(label, {
      id,
      style: {
        position: "absolute",
        left: 0,
        top: 0,
        width: 70,
        height: 18,
        fontFamily: vocabularyItalicFont,
        fontSize: 10,
        ...style,
      },
    }),
    jsx: createElement(
      Shape,
      {
        id,
        style: {
          position: "absolute",
          left: 0,
          top: 0,
          width: 70,
          height: 18,
          fontFamily: vocabularyItalicFont,
          fontSize: 10,
          ...style,
        },
      },
      label,
    ),
  };
}

function visualNode(id: string, style: VisualStyle): VocabularyNode {
  return {
    id,
    element: shape({
      id,
      style: {
        position: "absolute",
        left: 0,
        top: 0,
        width: 18,
        height: 18,
        ...style,
      },
    }),
    jsx: createElement(Shape, {
      id,
      style: {
        position: "absolute",
        left: 0,
        top: 0,
        width: 18,
        height: 18,
        ...style,
      },
    }),
  };
}

/** One page authoring every shared layout style value through layout containers and children. */
export function layoutVocabularyPage(prefix: string): VocabularyPage {
  const nodes: VocabularyNode[] = [
    ...layoutFlexContainerFragments.map((fragment, index) =>
      boxNode(
        `${prefix}-flex-container-${index}`,
        {
          width: 48,
          height: 24,
          ...fragment,
        },
        "#2563EB",
      ),
    ),
    ...layoutGridContainerFragments.map((fragment, index) =>
      boxNode(
        `${prefix}-grid-container-${index}`,
        {
          width: 48,
          height: 24,
          ...fragment,
        },
        "#059669",
      ),
    ),
    {
      id: `${prefix}-flex-children`,
      element: box({
        id: `${prefix}-flex-children`,
        style: { display: "flex", flexDirection: "row", gap: 4, width: 360 },
      }).append(
        ...layoutFlexChildFragments
          .filter((fragment) => fragment.alignSelf !== "baseline")
          .map((fragment, index) =>
            box({
              id: `${prefix}-flex-child-${index}`,
              style: { width: 40, height: 20, ...fragment },
            }).append(
              shape({
                id: `${prefix}-flex-child-${index}-child`,
                style: { width: 8, height: 6, background: "#7C3AED" },
              }),
            ),
          ),
        text("Baseline", {
          id: `${prefix}-flex-baseline-text`,
          style: {
            width: 40,
            height: 20,
            alignSelf: "baseline",
            fontSize: 10,
            fontFamily: vocabularyItalicFont,
          },
        }),
      ),
      jsx: createElement(
        Box,
        {
          id: `${prefix}-flex-children`,
          style: { display: "flex", flexDirection: "row", gap: 4, width: 360 },
        },
        ...layoutFlexChildFragments
          .filter((fragment) => fragment.alignSelf !== "baseline")
          .map((fragment, index) =>
            createElement(
              Box,
              {
                key: index,
                id: `${prefix}-flex-child-${index}`,
                style: { width: 40, height: 20, ...fragment },
              },
              createElement(Shape, {
                id: `${prefix}-flex-child-${index}-child`,
                style: { width: 8, height: 6, background: "#7C3AED" },
              }),
            ),
          ),
        createElement(
          Text,
          {
            id: `${prefix}-flex-baseline-text`,
            style: {
              width: 40,
              height: 20,
              alignSelf: "baseline",
              fontSize: 10,
              fontFamily: vocabularyItalicFont,
            },
          },
          "Baseline",
        ),
      ),
    },
    {
      id: `${prefix}-grid-children`,
      element: box({
        id: `${prefix}-grid-children`,
        style: {
          display: "grid",
          gridTemplateColumns: "repeat(6, 40px)",
          width: 260,
        },
      }).append(
        ...layoutGridChildFragments.map((fragment, index) =>
          box({
            id: `${prefix}-grid-child-${index}`,
            style: { width: 40, height: 20, ...fragment },
          }).append(
            shape({
              id: `${prefix}-grid-child-${index}-child`,
              style: { width: 8, height: 6, background: "#DB2777" },
            }),
          ),
        ),
      ),
      jsx: createElement(
        Box,
        {
          id: `${prefix}-grid-children`,
          style: {
            display: "grid",
            gridTemplateColumns: "repeat(6, 40px)",
            width: 260,
          },
        },
        ...layoutGridChildFragments.map((fragment, index) =>
          createElement(
            Box,
            {
              key: index,
              id: `${prefix}-grid-child-${index}`,
              style: { width: 40, height: 20, ...fragment },
            },
            createElement(Shape, {
              id: `${prefix}-grid-child-${index}-child`,
              style: { width: 8, height: 6, background: "#DB2777" },
            }),
          ),
        ),
      ),
    },
    ...layoutLeafFragments.map((fragment, index) =>
      boxNode(
        `${prefix}-leaf-${index}`,
        {
          width: 32,
          height: 20,
          background: "#CBD5E1",
          ...fragment,
        },
        "#334155",
      ),
    ),
  ];
  return page({ id: `${prefix}-layout-vocabulary`, nodes });
}

/** One page authoring every shared text style value on inline rich text. */
export function textVocabularyPage(prefix: string): VocabularyPage {
  return page({
    id: `${prefix}-text-vocabulary`,
    nodes: textStyleFragments.map((fragment, index) =>
      shapeNode(`${prefix}-text-${index}`, fragment, `Text ${index}`),
    ),
  });
}

/** One page authoring every shared visual style value on shapes. */
export function visualVocabularyPage(prefix: string): VocabularyPage {
  return page({
    id: `${prefix}-visual-vocabulary`,
    nodes: visualStyleFragments.map((fragment, index) =>
      visualNode(`${prefix}-visual-${index}`, fragment),
    ),
  });
}

const chartGroups = [
  {
    kind: "column" as const,
    data: {
      kind: "shared-categories" as const,
      categories: ["Q1", "Q2"],
    },
    series: [{ name: "Series", values: [1, 2] }],
  },
];

const vocabularyChartStyle = {
  position: "absolute" as const,
  left: 0,
  top: 0,
  width: 120,
  height: 40,
};

const vocabularyShapeStyle: VocabularyBoxStyle = {
  position: "absolute" as const,
  left: 0,
  top: 0,
  width: 48,
  height: 24,
  background: "#336699",
};

const blockScope = createMotionScopeHandle();
const endScope = createMotionScopeHandle();
const namedScope = createMotionScopeHandle();

const entranceVocabulary = [
  ["appear", appear()],
  ["fade", fade()],
  ["wipe-top", wipe({ from: "top" })],
  ["wipe-bottom", wipe({ from: "bottom" })],
  ["wipe-left", wipe({ from: "left" })],
  ["wipe-right", wipe({ from: "right" })],
  ["zoom", zoom()],
  ["fly-left", fly({ from: "left" })],
  ["fly-right", fly({ from: "right" })],
  ["fly-top", fly({ from: "top" })],
  ["fly-bottom", fly({ from: "bottom" })],
  ["float-up", floatUp()],
  ["float-down", floatDown()],
  ["spin-in", spinIn()],
  ["stretch", stretch()],
] as const;

const exitVocabulary = [
  ["disappear", disappear()],
  ["fade-out", fadeOut()],
  ["wipe-top", wipeOut({ from: "top" })],
  ["fly-left", flyOut({ from: "left" })],
  ["zoom-out", zoomOut()],
  ["float-out", floatOut()],
  ["spin-out", spinOut()],
  ["collapse", collapse()],
] as const;

function motionShape(
  id: string,
  props: Record<string, unknown>,
): VocabularyNode {
  return {
    id,
    element: shape({
      id,
      style: vocabularyShapeStyle,
      ...props,
    } as never),
    jsx: createElement(Shape, {
      id,
      style: vocabularyShapeStyle,
      ...props,
    } as never),
  };
}

/**
 * One page authoring every shared motion value: all presets, directions, text and chart build
 * granularities, stepped and repeated declarations, and scope-relative start timing.
 */
export function motionVocabularyPage(prefix: string): VocabularyPage {
  const textNodes = (
    [
      ["paragraph", "Paragraph text"],
      ["word", "Word text"],
      ["letter", "Letter text"],
    ] as const
  ).map(([by, label]) => ({
    id: `${prefix}-motion-text-${by}`,
    element: text(label, {
      id: `${prefix}-motion-text-${by}`,
      enter: fade({ by }),
      style: { ...vocabularyShapeStyle, width: 90, fontSize: 10 },
    }),
    jsx: createElement(
      Text,
      {
        id: `${prefix}-motion-text-${by}`,
        enter: fade({ by }),
        style: { ...vocabularyShapeStyle, width: 90, fontSize: 10 },
      },
      label,
    ),
  }));
  const chartNodes = (
    ["series", "category", "seriesElements", "categoryElements"] as const
  ).map((by) => ({
    id: `${prefix}-motion-chart-${by}`,
    element: chart({
      id: `${prefix}-motion-chart-${by}`,
      groups: chartGroups,
      enter: fade({ by }),
      style: vocabularyChartStyle,
    }),
    jsx: createElement(Chart, {
      id: `${prefix}-motion-chart-${by}`,
      groups: chartGroups,
      enter: fade({ by }),
      style: vocabularyChartStyle,
    }),
  }));
  const scopeContent = (scope: typeof blockScope, id: string): CommonNode =>
    motionScope(scope).append(
      shape({
        id: `${id}-member`,
        enter: fade(),
        style: { ...vocabularyShapeStyle, width: 20, height: 10 },
      }),
    );
  const scopeContentJsx = (scope: typeof blockScope, id: string): ReactNode =>
    createElement(
      MotionScope,
      { scope },
      createElement(Shape, {
        id: `${id}-member`,
        enter: fade(),
        style: { ...vocabularyShapeStyle, width: 20, height: 10 },
      }),
    );
  return page({
    id: `${prefix}-motion-vocabulary`,
    nodes: [
      ...entranceVocabulary.map(([suffix, effect]) =>
        motionShape(`${prefix}-motion-enter-${suffix}`, { enter: effect }),
      ),
      ...exitVocabulary.map(([suffix, effect]) =>
        motionShape(`${prefix}-motion-exit-${suffix}`, { exit: effect }),
      ),
      motionShape(`${prefix}-motion-emphasis-spin`, {
        emphasis: spin({ by: 90 }),
      }),
      motionShape(`${prefix}-motion-emphasis-fill`, {
        emphasis: fillColor({ from: "#111111", to: "#222222" }),
      }),
      motionShape(`${prefix}-motion-emphasis-breathe`, {
        emphasis: breathe({ period: 800, from: "#111111", to: "#222222" }),
      }),
      motionShape(`${prefix}-motion-emphasis-repeat`, {
        emphasis: repeat(spin({ by: 90 }), 2),
      }),
      motionShape(`${prefix}-motion-emphasis-forever`, {
        emphasis: repeat(
          breathe({ period: 400, from: "#111111", to: "#222222" }),
          "forever",
        ),
      }),
      motionShape(`${prefix}-motion-stepped-enter`, {
        enter: onStep(1, fade()),
      }),
      motionShape(`${prefix}-motion-stepped-exit`, {
        exit: onStep(1, fadeOut()),
      }),
      motionShape(`${prefix}-motion-stepped-emphasis`, {
        emphasis: onStep(1, spin({ by: 90 })),
      }),
      ...textNodes,
      ...chartNodes,
      {
        id: `${prefix}-motion-scope-block`,
        element: scopeContent(blockScope, `${prefix}-motion-scope-block`),
        jsx: scopeContentJsx(blockScope, `${prefix}-motion-scope-block`),
      },
      motionShape(`${prefix}-motion-start-at-start`, {
        enter: fade(),
        startAt: blockScope.start,
      }),
      motionShape(`${prefix}-motion-start-at-offset`, {
        enter: fade(),
        startAt: after(blockScope.start, 10),
      }),
      {
        id: `${prefix}-motion-scope-end`,
        element: scopeContent(endScope, `${prefix}-motion-scope-end`),
        jsx: scopeContentJsx(endScope, `${prefix}-motion-scope-end`),
      },
      motionShape(`${prefix}-motion-start-at-end`, {
        enter: fade(),
        startAt: endScope.end,
      }),
      {
        id: `${prefix}-motion-scope-named`,
        element: motionScope(namedScope, {
          publishStart: namedScope.cue("mid"),
        }).append(
          shape({
            id: `${prefix}-motion-scope-named-member`,
            enter: fade(),
            style: { ...vocabularyShapeStyle, width: 20, height: 10 },
          }),
        ),
        jsx: createElement(
          MotionScope,
          { scope: namedScope, publishStart: namedScope.cue("mid") },
          createElement(Shape, {
            id: `${prefix}-motion-scope-named-member`,
            enter: fade(),
            style: { ...vocabularyShapeStyle, width: 20, height: 10 },
          }),
        ),
      },
      motionShape(`${prefix}-motion-start-at-named`, {
        enter: fade(),
        startAt: namedScope.cue("mid"),
      }),
    ],
  });
}

export type VocabularyKind = "layout" | "text" | "visual" | "motion";

/** Builds fresh vocabulary pages for one capability scenario. */
export function vocabularyPages(
  prefix: string,
  kinds: readonly VocabularyKind[],
): readonly VocabularyPage[] {
  const builders: Readonly<
    Record<VocabularyKind, (pagePrefix: string) => VocabularyPage>
  > = {
    layout: layoutVocabularyPage,
    text: textVocabularyPage,
    visual: visualVocabularyPage,
    motion: motionVocabularyPage,
  };
  return kinds.map((kind) => builders[kind](prefix));
}

const wideImage = { width: 16, height: 9, data: new Uint8Array(16 * 9 * 4) };
wideImage.data.fill(200);
const vocabularyWidePng = encodePng(wideImage);

/** One page per shared slide-background value, including theme colors, images, and bgRef. */
export function slideBackgroundVocabularyPages(
  prefix: string,
): readonly VocabularyPage[] {
  const backgrounds: readonly SlideBackground[] = [
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "bg1",
    "bg2",
    "dk1",
    "dk2",
    "folHlink",
    "hlink",
    "lt1",
    "none",
    "tx1",
    "tx2",
    { image: vocabularyWidePng, fit: "contain" },
    { image: vocabularyWidePng, fit: "cover" },
    { image: vocabularyWidePng, fit: "fill" },
    { image: vocabularyWidePng, position: "center" },
    { image: vocabularyWidePng, position: "top" },
    { image: vocabularyWidePng, position: "bottom" },
    { image: vocabularyWidePng, position: "left" },
    { image: vocabularyWidePng, position: "right" },
    { image: vocabularyWidePng, position: "top left" },
    { image: vocabularyWidePng, position: "top right" },
    { image: vocabularyWidePng, position: "bottom left" },
    { image: vocabularyWidePng, position: "bottom right" },
    { ref: 1001 },
  ];
  return backgrounds.map((background, index) => {
    const id = `${prefix}-background-${index}`;
    return {
      id,
      jsx: createElement(Slide, { id, background }),
      document: slide({ id, background }),
    };
  });
}
