import assert from "node:assert/strict";

import {
  createMorphScope,
  defaultColorMap,
  defineSlideLayout,
  defineTheme,
  linearGradient,
  radialGradient,
  transitions,
  type CommonNode,
  type SlideBackground,
  type Transition,
} from "@officedk/pptxdk";
import {
  audio,
  box,
  cell,
  chart,
  dateTime,
  deck,
  group,
  image,
  line,
  notes,
  paragraph,
  placeholder,
  row,
  shape,
  slide,
  slideLayout,
  slideMaster,
  slideNumber,
  span,
  sub,
  sup,
  table,
  text,
  video,
} from "@officedk/pptxdk/vanilla";
import { createElement, type ReactElement } from "react";

import { encodePng } from "../../../helpers/png.ts";
import type { CapabilityScenario } from "../../acceptance-runner.ts";
import {
  Audio,
  Box,
  Cell,
  Chart,
  DateTime,
  Deck,
  Group,
  Image,
  Line,
  Notes,
  P,
  Placeholder,
  Row,
  Shape,
  Slide,
  SlideLayout,
  SlideMaster,
  SlideNumber,
  Span,
  Sub,
  Sup,
  Table,
  Text,
  Video,
} from "../../adapters.ts";
import {
  authorItalicFont,
  authorSchemeColors,
  authorStyleVariants,
  type AuthorStyleVariant,
} from "../author-value-variants.ts";

const styleVocabularyTheme = defineTheme({
  name: "Style Vocabulary Theme",
  fonts: {
    major: authorItalicFont,
    minor: authorItalicFont,
    majorEastAsian: authorItalicFont,
    minorEastAsian: authorItalicFont,
  },
});

const png = (() => {
  const img = { width: 16, height: 9, data: new Uint8Array(16 * 9 * 4) };
  for (let index = 0; index < img.data.length; index += 4) {
    img.data.set([0x25, 0x63, 0xeb, 255], index);
  }
  return encodePng(img);
})();

const mp4 = Uint8Array.from(
  Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
);
const wav = (() => {
  const bytes = new Uint8Array(4096);
  bytes.set(
    Buffer.from(
      "5249464624f4010057415645666d74201000000001000100803e0000007d0000020010006461746100f40100",
      "hex",
    ),
  );
  return bytes;
})();

const fullStyleVariants: readonly AuthorStyleVariant[] = [
  ...authorStyleVariants,
  { eastAsianFontFamily: authorItalicFont },
];

function positionFor(index: number): {
  position: "absolute";
  left: number;
  top: number;
  width: number;
  height: number;
} {
  return {
    position: "absolute",
    left: 4 + (index % 16) * 38,
    top: 4 + Math.floor(index / 16) * 22,
    width: 30,
    height: 16,
  };
}

function variantStyle(
  variant: AuthorStyleVariant,
  index: number,
  options: { readonly forbidAutoWidth?: boolean } = {},
): Record<string, unknown> {
  const filtered =
    options.forbidAutoWidth && variant.width === "auto"
      ? Object.fromEntries(
          Object.entries(variant).filter(([key]) => key !== "width"),
        )
      : variant;
  if (filtered.position === "static") {
    return { width: 30, height: 16, ...filtered };
  }
  const placement = positionFor(index);
  return {
    ...placement,
    ...(filtered.width === "auto" ? { right: 2 } : {}),
    ...filtered,
  };
}

function pickVariantKeys(
  variants: readonly AuthorStyleVariant[],
  allowedKeys: ReadonlySet<string>,
): readonly Record<string, unknown>[] {
  return variants
    .map((variant) =>
      Object.fromEntries(
        Object.entries(variant).filter(([key]) => allowedKeys.has(key)),
      ),
    )
    .filter((entry) => Object.keys(entry).length > 0);
}

const layoutKeys = new Set(["display", "inset", "width", "position"]);

const imageVisualKeys = new Set([
  ...layoutKeys,
  "background",
  "border",
  "borderRadius",
  "opacity",
  "boxShadow",
  "softEdge",
  "rotate",
  "flipH",
  "flipV",
]);

const lineAllowedKeys = new Set([
  ...layoutKeys,
  "boxShadow",
  "opacity",
  "rotate",
  "flipH",
  "flipV",
]);

const groupAllowedKeys = new Set([
  ...layoutKeys,
  "fontFamily",
  "eastAsianFontFamily",
  "fontSize",
  "fontWeight",
  "fontStyle",
  "color",
  "lineHeight",
  "verticalAlign",
  "align",
  "spacingAfter",
  "letterSpacing",
  "textTransform",
  "textDecoration",
  "textStroke",
  "textShadow",
  "textWrap",
  "lang",
  "rotate",
  "flipH",
  "flipV",
]);

const tableTextKeys = new Set([
  "fontFamily",
  "eastAsianFontFamily",
  "fontSize",
  "fontWeight",
  "fontStyle",
  "color",
  "lineHeight",
  "align",
  "verticalAlign",
  "letterSpacing",
  "textTransform",
  "textDecoration",
  "textShadow",
  "textStroke",
  "lang",
]);

const tableAllowedKeys = new Set([
  ...layoutKeys,
  ...tableTextKeys,
  "background",
  "border",
]);

const rowCellAllowedKeys = new Set([...tableTextKeys, "background", "border"]);

const chartAllowedKeys = new Set([
  "display",
  "inset",
  "position",
  ...tableTextKeys,
  "spacingAfter",
]);

const runAllowedKeys = new Set([
  "fontFamily",
  "eastAsianFontFamily",
  "fontSize",
  "fontWeight",
  "fontStyle",
  "color",
  "letterSpacing",
  "textTransform",
  "textDecoration",
  "textShadow",
  "textStroke",
  "lang",
]);

const paragraphAllowedKeys = new Set([
  ...runAllowedKeys,
  "align",
  "lineHeight",
  "spacingAfter",
]);

const notesAllowedKeys = new Set([
  ...paragraphAllowedKeys,
  "textWrap",
  "verticalAlign",
]);

const containerVariants = [
  { display: "block" },
  { display: "flex" },
  { display: "grid" },
  { display: "none" },
  { display: "flex", flexDirection: "row" },
  { display: "flex", flexDirection: "row-reverse" },
  { display: "flex", flexDirection: "column" },
  { display: "flex", flexDirection: "column-reverse" },
  { display: "flex", flexWrap: "nowrap" },
  { display: "flex", flexWrap: "wrap" },
  { display: "flex", justifyContent: "start" },
  { display: "flex", justifyContent: "end" },
  { display: "flex", justifyContent: "center" },
  { display: "flex", justifyContent: "flex-start" },
  { display: "flex", justifyContent: "flex-end" },
  { display: "flex", justifyContent: "space-between" },
  { display: "flex", justifyContent: "space-around" },
  { display: "flex", justifyContent: "space-evenly" },
  { display: "flex", alignItems: "start" },
  { display: "flex", alignItems: "end" },
  { display: "flex", alignItems: "center" },
  { display: "flex", alignItems: "flex-start" },
  { display: "flex", alignItems: "flex-end" },
  { display: "flex", alignItems: "stretch" },
  { display: "flex", alignItems: "baseline" },
  { display: "flex", alignContent: "start" },
  { display: "flex", alignContent: "end" },
  { display: "flex", alignContent: "center" },
  { display: "flex", alignContent: "flex-start" },
  { display: "flex", alignContent: "flex-end" },
  { display: "flex", alignContent: "space-between" },
  { display: "flex", alignContent: "space-around" },
  { display: "flex", alignContent: "space-evenly" },
  { display: "flex", alignContent: "stretch" },
  { display: "flex", gap: 0 },
  { display: "flex", rowGap: 0 },
  { display: "flex", columnGap: 0 },
  { display: "grid", gridTemplateColumns: "40px 40px" },
  { display: "grid", gridTemplateRows: "20px 20px" },
  { display: "grid", gridAutoRows: "auto" },
  { display: "grid", gridAutoRows: "1fr" },
  { display: "grid", justifyItems: "start" },
  { display: "grid", justifyItems: "end" },
  { display: "grid", justifyItems: "center" },
  { display: "grid", justifyItems: "flex-start" },
  { display: "grid", justifyItems: "flex-end" },
  { display: "grid", justifyItems: "stretch" },
  { position: "relative" },
  { position: "static" },
  { position: "absolute" },
] as const;

const flexItemVariants = [
  { flexGrow: 0 },
  { flexGrow: 1 },
  { flexShrink: 0 },
  { flexShrink: 1 },
  { flexBasis: 0 },
  { flexBasis: "auto" },
  { flex: 0 },
  { flex: 1 },
  ...(
    [
      "auto",
      "baseline",
      "start",
      "end",
      "center",
      "stretch",
      "flex-start",
      "flex-end",
    ] as const
  ).map((alignSelf) => ({ alignSelf })),
] as const;

const gridItemVariants = [
  { gridColumn: 1 },
  { gridColumn: "1 / span 2" },
  { gridRow: 1 },
  { gridRow: "1 / span 2" },
  ...(
    [
      "auto",
      "start",
      "end",
      "center",
      "stretch",
      "flex-start",
      "flex-end",
    ] as const
  ).map((justifySelf) => ({ justifySelf })),
  ...(
    [
      "auto",
      "start",
      "end",
      "center",
      "stretch",
      "flex-start",
      "flex-end",
    ] as const
  ).map((alignSelf) => ({ alignSelf })),
] as const;

const linkVariants = [
  { link: { action: "home" as const } },
  { link: { url: "https://example.com/style-vocabulary" } },
] as const;

const linePorts = [
  ["right", "left"],
  ["right", "right"],
  ["right", "top"],
  ["right", "bottom"],
  ["left", "left"],
  ["top", "bottom"],
] as const;

const backgroundPositions = [
  "center",
  "top",
  "bottom",
  "left",
  "right",
  "top left",
  "top right",
  "bottom left",
  "bottom right",
] as const;

const allBackgroundValues: readonly SlideBackground[] = [
  ...authorSchemeColors,
  "none",
  linearGradient(45, "#2563EB", "#7C3AED"),
  radialGradient("#FDF2F8", "#831843"),
  ...backgroundPositions.map((position) => ({
    image: png,
    fit: "cover" as const,
    position,
  })),
  { image: png, fit: "fill" },
  { image: png, fit: "cover" },
  { image: png, fit: "contain" },
  { ref: 1001 },
  { ref: 1002 },
  { ref: 1003 },
];

const rootSlideStyles: readonly Record<string, unknown>[] = [
  ...containerVariants,
  { position: "relative", bottom: "auto" },
  ...pickVariantKeys(fullStyleVariants, notesAllowedKeys),
  ...allBackgroundValues.map((background) => ({ background })),
];

const transitionVariants: readonly Transition[] = [
  transitions.flip({ direction: "left", fallback: transitions.fade() }),
  transitions.flip({
    direction: "right",
    fallback: transitions.push({ from: "top" }),
  }),
  transitions.strips({ direction: "leftUp" }),
  transitions.strips({ direction: "rightUp" }),
  transitions.strips({ direction: "leftDown" }),
  transitions.strips({ direction: "rightDown" }),
  transitions.morph({ by: "object", fallback: transitions.fade() }),
  transitions.morph({
    by: "word",
    fallback: transitions.push({ from: "bottom" }),
  }),
  transitions.morph({
    by: "character",
    fallback: transitions.strips({ direction: "leftUp" }),
  }),
];

const simpleChartGroups = [
  {
    kind: "column" as const,
    data: { kind: "shared-categories" as const, categories: ["A", "B"] },
    series: [{ name: "S", values: [1, 2] }],
  },
];

function containerStyleFor(
  variant: (typeof containerVariants)[number],
  index: number,
): Record<string, unknown> {
  return "position" in variant && variant.position === "static"
    ? { width: 60, height: 30, ...variant }
    : { ...positionFor(index * 2), width: 60, height: 30, ...variant };
}

const layoutDefinition = defineSlideLayout({
  id: "style-vocabulary-layout",
  name: "Style Vocabulary Layout",
  type: "obj",
  preserve: true,
  placeholders: {
    content: {
      type: "obj",
      idx: 1,
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 200,
        height: 100,
      },
    },
  },
  footerPlaceholders: {
    dateTime: { style: { fontSize: 10, color: "#0F172A" }, visible: false },
    footer: { style: { fontSize: 10, color: "#0F172A" }, visible: false },
    slideNumber: { style: { fontSize: 10, color: "#0F172A" }, visible: false },
  },
});

const sharedMorphScope = createMorphScope();
const sharedMorphKeys = {
  box: sharedMorphScope.handle("style-box"),
  chart: sharedMorphScope.handle("style-chart"),
  group: sharedMorphScope.handle("style-group"),
  image: sharedMorphScope.handle("style-image"),
  line: sharedMorphScope.handle("style-line"),
  placeholder: sharedMorphScope.handle("style-placeholder"),
  shape: sharedMorphScope.handle("style-shape"),
  table: sharedMorphScope.handle("style-table"),
  text: sharedMorphScope.handle("style-text"),
  video: sharedMorphScope.handle("style-video"),
} as const;

type ElementFactory = {
  vanilla(
    id: string,
    style: Record<string, unknown>,
    extra?: Record<string, unknown>,
  ): CommonNode;
  react(
    id: string,
    style: Record<string, unknown>,
    extra?: Record<string, unknown>,
  ): ReactElement;
};

function hostFactoriesFor(capability: string): ElementFactory {
  switch (capability) {
    case "box":
      return {
        vanilla: (id, style, extra) =>
          box({ id, style, ...extra }).append(
            shape({
              id: `${id}-c`,
              style: {
                width: 12,
                height: 10,
                background: "#2563EB",
                fontFamily: authorItalicFont,
                fontSize: 8,
                verticalAlign: "top",
              },
            }).append(span("B", { id: `${id}-cs` })),
          ),
        react: (id, style, extra) =>
          createElement(
            Box,
            { key: id, id, style, ...extra },
            createElement(
              Shape,
              {
                id: `${id}-c`,
                style: {
                  width: 12,
                  height: 10,
                  background: "#2563EB",
                  fontFamily: authorItalicFont,
                  fontSize: 8,
                  verticalAlign: "top",
                },
              },
              createElement(Span, { id: `${id}-cs` }, "B"),
            ),
          ),
      };
    case "group":
      return {
        vanilla: (id, style, extra) =>
          group({ id, style, ...extra }).append(
            shape({
              id: `${id}-c`,
              style: {
                position: "absolute",
                left: 0,
                top: 0,
                width: 10,
                height: 8,
                background: "#2563EB",
              },
            }),
          ),
        react: (id, style, extra) =>
          createElement(
            Group,
            { key: id, id, style, ...extra },
            createElement(Shape, {
              id: `${id}-c`,
              style: {
                position: "absolute",
                left: 0,
                top: 0,
                width: 10,
                height: 8,
                background: "#2563EB",
              },
            }),
          ),
      };
    case "line":
      return {
        vanilla: (id, style, extra) =>
          line({
            id,
            style,
            stroke: { color: "#0F172A", width: 1 },
            ...extra,
          }),
        react: (id, style, extra) =>
          createElement(Line, {
            key: id,
            id,
            style,
            stroke: { color: "#0F172A", width: 1 },
            ...extra,
          }),
      };
    case "image":
      return {
        vanilla: (id, style, extra) => image({ id, src: png, style, ...extra }),
        react: (id, style, extra) =>
          createElement(Image, { key: id, id, src: png, style, ...extra }),
      };
    case "video":
      return {
        vanilla: (id, style, extra) => video({ id, src: mp4, style, ...extra }),
        react: (id, style, extra) =>
          createElement(Video, { key: id, id, src: mp4, style, ...extra }),
      };
    case "audio":
      return {
        vanilla: (id, style, extra) => audio({ id, src: wav, style, ...extra }),
        react: (id, style, extra) =>
          createElement(Audio, { key: id, id, src: wav, style, ...extra }),
      };
    case "table":
      return {
        vanilla: (id, style, extra) =>
          table({ id, columns: [14, 14], style, ...extra }).append(
            row({ id: `${id}-r`, style: { height: 12 } }).append(
              cell("A", { id: `${id}-c1` }),
              cell("B", { id: `${id}-c2` }),
            ),
          ),
        react: (id, style, extra) =>
          createElement(
            Table,
            { key: id, id, columns: [14, 14], style, ...extra },
            createElement(
              Row,
              { id: `${id}-r`, style: { height: 12 } },
              createElement(Cell, { id: `${id}-c1` }, "A"),
              createElement(Cell, { id: `${id}-c2` }, "B"),
            ),
          ),
      };
    case "chart":
      return {
        vanilla: (id, style, extra) =>
          chart({ id, groups: simpleChartGroups, style, ...extra }),
        react: (id, style, extra) =>
          createElement(Chart, {
            key: id,
            id,
            groups: simpleChartGroups,
            style,
            ...extra,
          }),
      };
    case "text":
      return {
        vanilla: (id, style, extra) =>
          text(undefined, { id, style, ...extra }).append(
            paragraph(undefined, { id: `${id}-p` }).append(
              span("T", { id: `${id}-s` }),
            ),
          ),
        react: (id, style, extra) =>
          createElement(
            Text,
            { key: id, id, style, ...extra },
            createElement(
              P,
              { id: `${id}-p` },
              createElement(Span, { id: `${id}-s` }, "T"),
            ),
          ),
      };
    default:
      return {
        vanilla: (id, style, extra) =>
          shape({ id, style, ...extra }).append(span("S", { id: `${id}-s` })),
        react: (id, style, extra) =>
          createElement(
            Shape,
            { key: id, id, style, ...extra },
            createElement(Span, { id: `${id}-s` }, "S"),
          ),
      };
  }
}

function styleVariantsForCapability(
  capability: string,
): readonly Record<string, unknown>[] {
  switch (capability) {
    case "group":
      return pickVariantKeys(fullStyleVariants, groupAllowedKeys);
    case "line":
      return pickVariantKeys(fullStyleVariants, lineAllowedKeys);
    case "image":
    case "video":
      return pickVariantKeys(fullStyleVariants, imageVisualKeys);
    case "audio":
      return pickVariantKeys(fullStyleVariants, layoutKeys);
    case "table":
      return pickVariantKeys(fullStyleVariants, tableAllowedKeys);
    case "chart":
      return pickVariantKeys(fullStyleVariants, chartAllowedKeys);
    default:
      return fullStyleVariants;
  }
}

function supportsBaselineAlignSelf(capability: string): boolean {
  return (
    capability === "shape" || capability === "box" || capability === "text"
  );
}

function containerVariantsFor(capability: string) {
  return capability === "group"
    ? containerVariants.map((variant) =>
        "alignItems" in variant && variant.alignItems === "baseline"
          ? {
              display: "flex" as const,
              flexDirection: "column" as const,
              alignItems: "baseline" as const,
            }
          : variant,
      )
    : containerVariants;
}

const flowItemCapabilities = new Set([
  "audio",
  "box",
  "chart",
  "group",
  "image",
  "line",
  "shape",
  "table",
  "text",
  "video",
]);

function flexItemVariantsFor(capability: string) {
  return supportsBaselineAlignSelf(capability)
    ? flexItemVariants
    : flexItemVariants.filter(
        (variant) =>
          !("alignSelf" in variant && variant.alignSelf === "baseline"),
      );
}

function needsColumnBaselineItem(capability: string): boolean {
  return (
    flowItemCapabilities.has(capability) &&
    !supportsBaselineAlignSelf(capability)
  );
}

function supportsLinks(capability: string): boolean {
  return (
    capability === "shape" ||
    capability === "box" ||
    capability === "group" ||
    capability === "line" ||
    capability === "image" ||
    capability === "table" ||
    capability === "text"
  );
}

function buildCapabilityTree(capability: string): {
  readonly vanilla: () => CommonNode;
  readonly react: () => ReactElement;
} {
  if (capability === "notes") {
    const notesVariants = pickVariantKeys(fullStyleVariants, notesAllowedKeys);
    return {
      vanilla() {
        return deck({
          width: 640,
          height: 360,
          theme: styleVocabularyTheme,
        }).append(
          ...notesVariants.map((style, index) =>
            slide({ id: `notes-style-slide-${index}` }).append(
              notes(`Speaker note ${index}`, {
                id: `notes-style-${index}`,
                style,
              }),
            ),
          ),
        );
      },
      react() {
        return createElement(
          Deck,
          { width: 640, height: 360, theme: styleVocabularyTheme },
          ...notesVariants.map((style, index) =>
            createElement(
              Slide,
              {
                key: `notes-slide-${index}`,
                id: `notes-style-slide-${index}`,
              },
              createElement(
                Notes,
                { id: `notes-style-${index}`, style },
                `Speaker note ${index}`,
              ),
            ),
          ),
        );
      },
    };
  }

  if (capability === "slide-background") {
    const layouts = allBackgroundValues.map((background, index) =>
      defineSlideLayout({
        id: `bg-vocab-layout-${index}`,
        name: `Background Vocabulary Layout ${index}`,
        type: "blank",
        preserve: true,
        background,
      }),
    );
    return {
      vanilla() {
        return deck({
          width: 640,
          height: 360,
          theme: styleVocabularyTheme,
        }).append(
          ...allBackgroundValues.map((background, index) =>
            slideMaster({
              id: `bg-vocab-master-${index}`,
              name: `Background Vocabulary Master ${index}`,
              background,
            }).append(slideLayout(layouts[index])),
          ),
          ...allBackgroundValues.map((background, index) =>
            slide({
              id: `bg-vocab-slide-${index}`,
              layout: layouts[index]!,
              background,
            }),
          ),
        );
      },
      react() {
        return createElement(
          Deck,
          { width: 640, height: 360, theme: styleVocabularyTheme },
          ...allBackgroundValues.map((background, index) =>
            createElement(
              SlideMaster,
              {
                key: `bg-master-${index}`,
                id: `bg-vocab-master-${index}`,
                name: `Background Vocabulary Master ${index}`,
                background,
              },
              createElement(SlideLayout, { layout: layouts[index]! }),
            ),
          ),
          ...allBackgroundValues.map((background, index) =>
            createElement(Slide, {
              key: `bg-slide-${index}`,
              id: `bg-vocab-slide-${index}`,
              layout: layouts[index]!,
              background,
            }),
          ),
        );
      },
    };
  }

  if (capability === "transition") {
    const layouts = transitionVariants.map((transition, index) =>
      defineSlideLayout({
        id: `tr-vocab-layout-${index}`,
        name: `Transition Vocabulary Layout ${index}`,
        type: "blank",
        preserve: true,
        transition,
      }),
    );
    return {
      vanilla() {
        return deck({
          width: 640,
          height: 360,
          theme: styleVocabularyTheme,
        }).append(
          ...transitionVariants.map((transition, index) =>
            slideMaster({
              id: `tr-vocab-master-${index}`,
              name: `Transition Vocabulary Master ${index}`,
              transition,
            }).append(slideLayout(layouts[index])),
          ),
          slide({ id: "tr-vocab-slide-0", layout: layouts[0]! }),
        );
      },
      react() {
        return createElement(
          Deck,
          { width: 640, height: 360, theme: styleVocabularyTheme },
          ...transitionVariants.map((transition, index) =>
            createElement(
              SlideMaster,
              {
                key: `tr-master-${index}`,
                id: `tr-vocab-master-${index}`,
                name: `Transition Vocabulary Master ${index}`,
                transition,
              },
              createElement(SlideLayout, { layout: layouts[index]! }),
            ),
          ),
          createElement(Slide, {
            id: "tr-vocab-slide-0",
            layout: layouts[0]!,
          }),
        );
      },
    };
  }

  const factory = hostFactoriesFor(capability);
  const isFlowCapability = flowItemCapabilities.has(capability);
  const isContainerCapability = capability === "box" || capability === "group";
  const needsMasterLayout =
    capability === "placeholder" || capability === "masters";
  const variants = isFlowCapability
    ? styleVariantsForCapability(capability)
    : [];
  const forbidAutoWidth = capability === "chart" || capability === "table";
  const rowCellVariants = pickVariantKeys(
    fullStyleVariants,
    rowCellAllowedKeys,
  );
  const inlineRunVariants = pickVariantKeys(fullStyleVariants, runAllowedKeys);
  const paraVariants = pickVariantKeys(fullStyleVariants, paragraphAllowedKeys);

  const rootLayouts =
    capability === "text"
      ? rootSlideStyles.map((style, index) =>
          defineSlideLayout({
            id: `text-root-layout-${index}`,
            name: `Text Root Layout ${index}`,
            type: "blank",
            preserve: true,
            style,
          }),
        )
      : [];

  const declarationStyle = {
    position: "absolute" as const,
    left: 640,
    top: 4,
    width: 120,
    height: 40,
    background: "#2563EB" as const,
  };
  const plainDeclarationStyle = {
    position: "absolute" as const,
    left: 640,
    top: 4,
    width: 120,
    height: 40,
  };

  function capabilityDeclarationVanilla(): CommonNode[] {
    switch (capability) {
      case "shape":
        return [
          shape({
            id: "declaration-shape",
            style: declarationStyle,
            morphKey: sharedMorphKeys.shape,
          }),
        ];
      case "box":
        return [
          box({
            id: "declaration-box",
            style: declarationStyle,
            morphKey: sharedMorphKeys.box,
          }).append(
            shape({
              id: "declaration-box-child",
              style: { width: 8, height: 8 },
            }),
          ),
        ];
      case "group":
        return [
          group({
            id: "declaration-group",
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.group,
          }).append(
            shape({
              id: "declaration-group-child",
              style: { width: 8, height: 8, background: "#2563EB" },
            }),
          ),
        ];
      case "line":
        return [
          shape({
            id: "style-line-anchor-a",
            style: {
              position: "absolute",
              left: 400,
              top: 40,
              width: 10,
              height: 10,
            },
          }),
          shape({
            id: "style-line-anchor-b",
            style: {
              position: "absolute",
              left: 600,
              top: 40,
              width: 10,
              height: 10,
            },
          }),
          line({
            id: "declaration-line",
            morphKey: sharedMorphKeys.line,
            from: { id: "style-line-anchor-a", port: "right" },
            to: { id: "style-line-anchor-b", port: "left" },
          }),
          ...linePorts.map(([fromPort, toPort], index) =>
            line({
              id: `line-port-${index}`,
              from: { id: "style-line-anchor-a", port: fromPort },
              to: { id: "style-line-anchor-b", port: toPort },
              stroke: {
                color: "#0F172A",
                width: 1,
                style:
                  index % 3 === 0
                    ? "solid"
                    : index % 3 === 1
                      ? "dashed"
                      : "dotted",
              },
            }),
          ),
        ];
      case "image":
        return [
          image({
            id: "declaration-image",
            src: png,
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.image,
          }),
        ];
      case "video":
        return [
          video({
            id: "declaration-video",
            src: mp4,
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.video,
          }),
        ];
      case "audio":
        return [
          audio({
            id: "declaration-audio",
            src: wav,
            style: plainDeclarationStyle,
          }),
        ];
      case "table":
        return [
          table({
            id: "declaration-table",
            columns: [60, 60],
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.table,
          }).append(
            row({ id: "declaration-row", style: { height: 20 } }).append(
              cell("A", { id: "declaration-cell-a" }),
              cell("B", { id: "declaration-cell-b" }),
            ),
          ),
        ];
      case "chart":
        return [
          chart({
            id: "declaration-chart",
            groups: simpleChartGroups,
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.chart,
          }),
        ];
      case "text":
        return [
          text(undefined, {
            id: "declaration-text",
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.text,
          }).append(
            paragraph(undefined, { id: "declaration-paragraph" }).append(
              span("Text", { id: "declaration-span" }),
            ),
          ),
        ];
      case "placeholder":
        return [
          placeholder({
            id: "declaration-placeholder",
            placeholder: "content",
            morphKey: sharedMorphKeys.placeholder,
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 200,
              height: 100,
            },
          }),
        ];
      default:
        return [];
    }
  }

  function capabilityDeclarationReact(): ReactElement[] {
    switch (capability) {
      case "shape":
        return [
          createElement(Shape, {
            key: "declaration-shape",
            id: "declaration-shape",
            style: declarationStyle,
            morphKey: sharedMorphKeys.shape,
          }),
        ];
      case "box":
        return [
          createElement(
            Box,
            {
              key: "declaration-box",
              id: "declaration-box",
              style: declarationStyle,
              morphKey: sharedMorphKeys.box,
            },
            createElement(Shape, {
              id: "declaration-box-child",
              style: { width: 8, height: 8 },
            }),
          ),
        ];
      case "group":
        return [
          createElement(
            Group,
            {
              key: "declaration-group",
              id: "declaration-group",
              style: plainDeclarationStyle,
              morphKey: sharedMorphKeys.group,
            },
            createElement(Shape, {
              id: "declaration-group-child",
              style: { width: 8, height: 8, background: "#2563EB" },
            }),
          ),
        ];
      case "line":
        return [
          createElement(Shape, {
            key: "style-line-anchor-a",
            id: "style-line-anchor-a",
            style: {
              position: "absolute",
              left: 400,
              top: 40,
              width: 10,
              height: 10,
            },
          }),
          createElement(Shape, {
            key: "style-line-anchor-b",
            id: "style-line-anchor-b",
            style: {
              position: "absolute",
              left: 600,
              top: 40,
              width: 10,
              height: 10,
            },
          }),
          createElement(Line, {
            key: "declaration-line",
            id: "declaration-line",
            morphKey: sharedMorphKeys.line,
            from: { id: "style-line-anchor-a", port: "right" },
            to: { id: "style-line-anchor-b", port: "left" },
          }),
          ...linePorts.map(([fromPort, toPort], index) =>
            createElement(Line, {
              key: `line-${index}`,
              id: `line-port-${index}`,
              from: { id: "style-line-anchor-a", port: fromPort },
              to: { id: "style-line-anchor-b", port: toPort },
              stroke: {
                color: "#0F172A",
                width: 1,
                style:
                  index % 3 === 0
                    ? "solid"
                    : index % 3 === 1
                      ? "dashed"
                      : "dotted",
              },
            }),
          ),
        ];
      case "image":
        return [
          createElement(Image, {
            key: "declaration-image",
            id: "declaration-image",
            src: png,
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.image,
          }),
        ];
      case "video":
        return [
          createElement(Video, {
            key: "declaration-video",
            id: "declaration-video",
            src: mp4,
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.video,
          }),
        ];
      case "audio":
        return [
          createElement(Audio, {
            key: "declaration-audio",
            id: "declaration-audio",
            src: wav,
            style: plainDeclarationStyle,
          }),
        ];
      case "table":
        return [
          createElement(
            Table,
            {
              key: "declaration-table",
              id: "declaration-table",
              columns: [60, 60],
              style: plainDeclarationStyle,
              morphKey: sharedMorphKeys.table,
            },
            createElement(
              Row,
              { id: "declaration-row", style: { height: 20 } },
              createElement(Cell, { id: "declaration-cell-a" }, "A"),
              createElement(Cell, { id: "declaration-cell-b" }, "B"),
            ),
          ),
        ];
      case "chart":
        return [
          createElement(Chart, {
            key: "declaration-chart",
            id: "declaration-chart",
            groups: simpleChartGroups,
            style: plainDeclarationStyle,
            morphKey: sharedMorphKeys.chart,
          }),
        ];
      case "text":
        return [
          createElement(
            Text,
            {
              key: "declaration-text",
              id: "declaration-text",
              style: plainDeclarationStyle,
              morphKey: sharedMorphKeys.text,
            },
            createElement(
              P,
              { id: "declaration-paragraph" },
              createElement(Span, { id: "declaration-span" }, "Text"),
            ),
          ),
        ];
      case "placeholder":
        return [
          createElement(Placeholder, {
            key: "declaration-placeholder",
            id: "declaration-placeholder",
            placeholder: "content",
            morphKey: sharedMorphKeys.placeholder,
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 200,
              height: 100,
            },
          }),
        ];
      default:
        return [];
    }
  }

  return {
    vanilla() {
      const deckNode = deck({
        width: 1280,
        height: 720,
        theme: styleVocabularyTheme,
      });

      if (needsMasterLayout) {
        deckNode.append(
          slideMaster({
            id: "style-vocabulary-master",
            name: "Style Vocabulary Master",
            placeholders: {
              hdr: {
                type: "hdr",
                style: {
                  position: "absolute",
                  left: 20,
                  top: 4,
                  width: 200,
                  height: 20,
                },
              },
            },
          }).append(slideLayout(layoutDefinition)),
        );
      }

      const mainSlide = (
        needsMasterLayout
          ? slide({ id: "style-vocabulary-slide", layout: layoutDefinition })
          : slide({ id: "style-vocabulary-slide" })
      ).append(
        ...variants.map((variant, index) =>
          factory.vanilla(
            `style-variant-${index}`,
            variantStyle(variant, index, { forbidAutoWidth }),
          ),
        ),
        ...(isContainerCapability
          ? containerVariantsFor(capability).map((variant, index) => {
              const cStyle = containerStyleFor(variant, index);
              const childStyle = {
                width: 14,
                height: 10,
                background: "#2563EB" as const,
                fontFamily: authorItalicFont,
                fontSize: 8,
                verticalAlign: "top" as const,
              };
              return capability === "group"
                ? group({
                    id: `container-variant-${index}`,
                    style: cStyle,
                  }).append(
                    shape({
                      id: `container-child-${index}`,
                      style: {
                        position: "absolute",
                        left: 0,
                        top: 0,
                        ...childStyle,
                      },
                    }).append(span("C", { id: `container-child-s-${index}` })),
                  )
                : box({
                    id: `container-variant-${index}`,
                    style: cStyle,
                  }).append(
                    shape({
                      id: `container-child-${index}`,
                      style: childStyle,
                    }).append(span("C", { id: `container-child-s-${index}` })),
                  );
            })
          : []),
        ...capabilityDeclarationVanilla(),
        ...(supportsLinks(capability)
          ? linkVariants.map((variant, index) =>
              factory.vanilla(
                `link-variant-${index}`,
                {
                  ...positionFor(index + 40),
                  ...(capability === "box" ? { background: "#2563EB" } : {}),
                },
                variant,
              ),
            )
          : []),
        ...(isFlowCapability
          ? [
              box({
                id: "style-flex-host",
                style: {
                  display: "flex",
                  flexDirection: "row",
                  gap: 2,
                  position: "absolute",
                  left: 4,
                  top: 360,
                  width: 720,
                  height: 48,
                },
              }).append(
                ...flexItemVariantsFor(capability).map((variant, index) =>
                  factory.vanilla(`flex-item-${index}`, {
                    width: 28,
                    height: 16,
                    minWidth: 16,
                    minHeight: 10,
                    ...(capability === "shape" || capability === "text"
                      ? {
                          fontFamily: authorItalicFont,
                          fontSize: 8,
                          verticalAlign: "top",
                        }
                      : capability === "box" &&
                          "alignSelf" in variant &&
                          variant.alignSelf === "baseline"
                        ? {
                            display: "flex",
                            flexDirection: "row",
                            flexWrap: "nowrap",
                            alignItems: "flex-start",
                          }
                        : {}),
                    ...variant,
                  }),
                ),
              ),
              ...(needsColumnBaselineItem(capability)
                ? [
                    box({
                      id: "style-flex-col-baseline-host",
                      style: {
                        display: "flex",
                        flexDirection: "column",
                        gap: 2,
                        position: "absolute",
                        left: 740,
                        top: 360,
                        width: 64,
                        height: 48,
                      },
                    }).append(
                      factory.vanilla("flex-col-baseline-item", {
                        width: 28,
                        height: 16,
                        alignSelf: "baseline",
                      }),
                    ),
                  ]
                : []),
              box({
                id: "style-grid-host",
                style: {
                  display: "grid",
                  gridTemplateColumns: "40px 40px",
                  gridAutoRows: "24px",
                  position: "absolute",
                  left: 4,
                  top: 420,
                  width: 360,
                  height: 240,
                },
              }).append(
                ...gridItemVariants.map((variant, index) =>
                  factory.vanilla(`grid-item-${index}`, {
                    width: 28,
                    height: 16,
                    ...variant,
                  }),
                ),
              ),
            ]
          : []),
      );
      deckNode.append(mainSlide);

      if (capability === "table") {
        deckNode.append(
          slide({ id: "style-table-rows-cells" }).append(
            table({
              id: "style-table-vocab",
              columns: [120, 120],
              style: {
                position: "absolute",
                left: 16,
                top: 16,
                width: 240,
                height: 600,
              },
            }).append(
              ...rowCellVariants.map((rcStyle, index) =>
                row({
                  id: `style-row-${index}`,
                  style: { height: 14, ...rcStyle },
                }).append(
                  cell("R", { id: `style-cell-a-${index}`, style: rcStyle }),
                  cell("C", { id: `style-cell-b-${index}` }),
                ),
              ),
            ),
          ),
        );
      }

      if (capability === "text") {
        deckNode.append(
          ...rootSlideStyles.map((rStyle, index) =>
            slideMaster({
              id: `text-root-master-${index}`,
              name: `Text Root Master ${index}`,
              style: rStyle,
            }).append(slideLayout(rootLayouts[index])),
          ),
          ...rootSlideStyles.map((rStyle, index) =>
            slide({
              id: `text-root-slide-${index}`,
              layout: rootLayouts[index]!,
              style: rStyle,
            }).append(
              shape({
                id: `text-root-child-${index}`,
                style: {
                  width: 20,
                  height: 14,
                  background: "#2563EB",
                  fontFamily: authorItalicFont,
                  fontSize: 8,
                  verticalAlign: "top",
                },
              }).append(span("R", { id: `text-root-child-s-${index}` })),
            ),
          ),
          slide({ id: "style-inline-runs" }).append(
            text(undefined, {
              id: "style-inline-host",
              style: {
                position: "absolute",
                left: 16,
                top: 16,
                width: 960,
                height: 640,
              },
            }).append(
              ...paraVariants.map((pStyle, index) =>
                paragraph(undefined, {
                  id: `style-para-${index}`,
                  style: pStyle,
                }).append(
                  span(`P${index}`, { id: `style-para-span-${index}` }),
                ),
              ),
              ...inlineRunVariants.map((rStyle, index) =>
                paragraph(undefined, { id: `style-run-p-${index}` }).append(
                  span("sp", { id: `style-span-${index}`, style: rStyle }),
                  sup("up", { id: `style-sup-${index}`, style: rStyle }),
                  sub("dn", { id: `style-sub-${index}`, style: rStyle }),
                  slideNumber({ id: `style-sldnum-${index}`, style: rStyle }),
                  dateTime({
                    id: `style-dt-${index}`,
                    format: "datetime1",
                    style: rStyle,
                  }),
                ),
              ),
            ),
          ),
        );
      }

      if (capability === "masters") {
        deckNode.append(
          slide({
            id: "style-color-map",
            colorMapOverride: { ...defaultColorMap, accent1: "dk1" },
          }),
        );
      }

      return deckNode;
    },

    react() {
      const extraChildren: ReactElement[] = [];

      if (capability === "table") {
        extraChildren.push(
          createElement(
            Slide,
            { key: "table-rc", id: "style-table-rows-cells" },
            createElement(
              Table,
              {
                id: "style-table-vocab",
                columns: [120, 120],
                style: {
                  position: "absolute",
                  left: 16,
                  top: 16,
                  width: 240,
                  height: 600,
                },
              },
              ...rowCellVariants.map((rcStyle, index) =>
                createElement(
                  Row,
                  {
                    key: `row-${index}`,
                    id: `style-row-${index}`,
                    style: { height: 14, ...rcStyle },
                  },
                  createElement(
                    Cell,
                    { id: `style-cell-a-${index}`, style: rcStyle },
                    "R",
                  ),
                  createElement(Cell, { id: `style-cell-b-${index}` }, "C"),
                ),
              ),
            ),
          ),
        );
      }

      if (capability === "text") {
        extraChildren.push(
          ...rootSlideStyles.map((rStyle, index) =>
            createElement(
              SlideMaster,
              {
                key: `text-master-${index}`,
                id: `text-root-master-${index}`,
                name: `Text Root Master ${index}`,
                style: rStyle,
              },
              createElement(SlideLayout, { layout: rootLayouts[index]! }),
            ),
          ),
          ...rootSlideStyles.map((rStyle, index) =>
            createElement(
              Slide,
              {
                key: `text-slide-${index}`,
                id: `text-root-slide-${index}`,
                layout: rootLayouts[index]!,
                style: rStyle,
              },
              createElement(
                Shape,
                {
                  id: `text-root-child-${index}`,
                  style: {
                    width: 20,
                    height: 14,
                    background: "#2563EB",
                    fontFamily: authorItalicFont,
                    fontSize: 8,
                    verticalAlign: "top",
                  },
                },
                createElement(Span, { id: `text-root-child-s-${index}` }, "R"),
              ),
            ),
          ),
          createElement(
            Slide,
            { key: "inline-runs", id: "style-inline-runs" },
            createElement(
              Text,
              {
                id: "style-inline-host",
                style: {
                  position: "absolute",
                  left: 16,
                  top: 16,
                  width: 960,
                  height: 640,
                },
              },
              ...paraVariants.map((pStyle, index) =>
                createElement(
                  P,
                  {
                    key: `para-${index}`,
                    id: `style-para-${index}`,
                    style: pStyle,
                  },
                  createElement(
                    Span,
                    { id: `style-para-span-${index}` },
                    `P${index}`,
                  ),
                ),
              ),
              ...inlineRunVariants.map((rStyle, index) =>
                createElement(
                  P,
                  { key: `run-p-${index}`, id: `style-run-p-${index}` },
                  createElement(
                    Span,
                    { id: `style-span-${index}`, style: rStyle },
                    "sp",
                  ),
                  createElement(
                    Sup,
                    { id: `style-sup-${index}`, style: rStyle },
                    "up",
                  ),
                  createElement(
                    Sub,
                    { id: `style-sub-${index}`, style: rStyle },
                    "dn",
                  ),
                  createElement(SlideNumber, {
                    id: `style-sldnum-${index}`,
                    style: rStyle,
                  }),
                  createElement(DateTime, {
                    id: `style-dt-${index}`,
                    format: "datetime1",
                    style: rStyle,
                  }),
                ),
              ),
            ),
          ),
        );
      }

      if (capability === "masters") {
        extraChildren.push(
          createElement(Slide, {
            key: "style-color-map",
            id: "style-color-map",
            colorMapOverride: { ...defaultColorMap, accent1: "dk1" },
          }),
        );
      }

      return createElement(
        Deck,
        { width: 1280, height: 720, theme: styleVocabularyTheme },
        ...(needsMasterLayout
          ? [
              createElement(
                SlideMaster,
                {
                  key: "style-vocabulary-master",
                  id: "style-vocabulary-master",
                  name: "Style Vocabulary Master",
                  placeholders: {
                    hdr: {
                      type: "hdr",
                      style: {
                        position: "absolute",
                        left: 20,
                        top: 4,
                        width: 200,
                        height: 20,
                      },
                    },
                  },
                },
                createElement(SlideLayout, { layout: layoutDefinition }),
              ),
            ]
          : []),
        createElement(
          Slide,
          needsMasterLayout
            ? { id: "style-vocabulary-slide", layout: layoutDefinition }
            : { id: "style-vocabulary-slide" },
          ...variants.map((variant, index) =>
            factory.react(
              `style-variant-${index}`,
              variantStyle(variant, index, { forbidAutoWidth }),
            ),
          ),
          ...(isContainerCapability
            ? containerVariantsFor(capability).map((variant, index) => {
                const cStyle = containerStyleFor(variant, index);
                const childStyle = {
                  width: 14,
                  height: 10,
                  background: "#2563EB" as const,
                  fontFamily: authorItalicFont,
                  fontSize: 8,
                  verticalAlign: "top" as const,
                };
                return capability === "group"
                  ? createElement(
                      Group,
                      {
                        key: `container-${index}`,
                        id: `container-variant-${index}`,
                        style: cStyle,
                      },
                      createElement(
                        Shape,
                        {
                          id: `container-child-${index}`,
                          style: {
                            position: "absolute",
                            left: 0,
                            top: 0,
                            ...childStyle,
                          },
                        },
                        createElement(
                          Span,
                          { id: `container-child-s-${index}` },
                          "C",
                        ),
                      ),
                    )
                  : createElement(
                      Box,
                      {
                        key: `container-${index}`,
                        id: `container-variant-${index}`,
                        style: cStyle,
                      },
                      createElement(
                        Shape,
                        {
                          id: `container-child-${index}`,
                          style: childStyle,
                        },
                        createElement(
                          Span,
                          { id: `container-child-s-${index}` },
                          "C",
                        ),
                      ),
                    );
              })
            : []),
          ...capabilityDeclarationReact(),
          ...(supportsLinks(capability)
            ? linkVariants.map((variant, index) =>
                factory.react(
                  `link-variant-${index}`,
                  {
                    ...positionFor(index + 40),
                    ...(capability === "box" ? { background: "#2563EB" } : {}),
                  },
                  variant,
                ),
              )
            : []),
          ...(isFlowCapability
            ? [
                createElement(
                  Box,
                  {
                    key: "style-flex-host",
                    id: "style-flex-host",
                    style: {
                      display: "flex",
                      flexDirection: "row",
                      gap: 2,
                      position: "absolute",
                      left: 4,
                      top: 360,
                      width: 720,
                      height: 48,
                    },
                  },
                  ...flexItemVariantsFor(capability).map((variant, index) =>
                    factory.react(`flex-item-${index}`, {
                      width: 28,
                      height: 16,
                      minWidth: 16,
                      minHeight: 10,
                      ...(capability === "shape" || capability === "text"
                        ? {
                            fontFamily: authorItalicFont,
                            fontSize: 8,
                            verticalAlign: "top",
                          }
                        : capability === "box" &&
                            "alignSelf" in variant &&
                            variant.alignSelf === "baseline"
                          ? {
                              display: "flex",
                              flexDirection: "row",
                              flexWrap: "nowrap",
                              alignItems: "flex-start",
                            }
                          : {}),
                      ...variant,
                    }),
                  ),
                ),
                ...(needsColumnBaselineItem(capability)
                  ? [
                      createElement(
                        Box,
                        {
                          key: "style-flex-col-baseline-host",
                          id: "style-flex-col-baseline-host",
                          style: {
                            display: "flex",
                            flexDirection: "column",
                            gap: 2,
                            position: "absolute",
                            left: 740,
                            top: 360,
                            width: 64,
                            height: 48,
                          },
                        },
                        factory.react("flex-col-baseline-item", {
                          width: 28,
                          height: 16,
                          alignSelf: "baseline",
                        }),
                      ),
                    ]
                  : []),
                createElement(
                  Box,
                  {
                    key: "style-grid-host",
                    id: "style-grid-host",
                    style: {
                      display: "grid",
                      gridTemplateColumns: "40px 40px",
                      gridAutoRows: "24px",
                      position: "absolute",
                      left: 4,
                      top: 420,
                      width: 360,
                      height: 240,
                    },
                  },
                  ...gridItemVariants.map((variant, index) =>
                    factory.react(`grid-item-${index}`, {
                      width: 28,
                      height: 16,
                      ...variant,
                    }),
                  ),
                ),
              ]
            : []),
        ),
        ...extraChildren,
      );
    },
  };
}

/** Dense shared-vocabulary document authored through regular public declarations. */
export function buildStyleVocabularyDocument(capability = "shape"): CommonNode {
  return buildCapabilityTree(capability).vanilla();
}

/** One scenario per capability so every capability's own scenarios prove its declaration vocabulary. */
export function buildStyleVocabularyScenario(
  capability: CapabilityScenario["capability"],
): CapabilityScenario {
  const tree = buildCapabilityTree(capability);
  return {
    id: `style-vocabulary-${capability}`,
    capability,
    description: `Dense shared style and layout vocabulary authored on ${capability} declarations.`,
    visualCheckpoints: ["The vocabulary pages render without preview errors."],
    nativeCheckpoints: [
      "Every authored style remains editable as a native object.",
    ],
    jsx: tree.react,
    document: tree.vanilla,
    assert({ validation, preview }) {
      assert.equal(validation.errors.length, 0);
      assert.equal(validation.slides.length > 0, true);
      for (const page of preview.pages) {
        assert.deepEqual(page.errors, []);
      }
    },
  };
}
