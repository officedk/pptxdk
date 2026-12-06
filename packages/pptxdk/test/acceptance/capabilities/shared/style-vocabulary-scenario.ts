import assert from "node:assert/strict";

import {
  createMorphScope,
  defaultColorMap,
  defineSlideLayout,
  type CommonNode,
} from "@officedk/pptxdk";
import {
  audio,
  box,
  chart,
  cell,
  comment,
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
  span,
  table,
  text,
  video,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import {
  Box,
  Chart,
  Deck,
  Group,
  Image,
  Line,
  Placeholder,
  Shape,
  Slide,
  SlideLayout,
  SlideMaster,
  Text,
} from "../../adapters.ts";
import {
  authorItalicFont,
  authorStyleVariants,
  type AuthorStyleVariant,
} from "../author-value-variants.ts";

const png = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
);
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

/** Absolute placement unless the variant itself selects static positioning. */
function variantStyle(
  variant: AuthorStyleVariant,
  index: number,
): AuthorStyleVariant {
  if (variant.position === "static") {
    return { width: 30, height: 16, ...variant };
  }
  const placement = positionFor(index);
  return {
    ...placement,
    ...(variant.width === "auto" ? { right: 2 } : {}),
    ...variant,
  };
}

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
  { link: { action: "home" } },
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

function styleShapes(): CommonNode[] {
  return authorStyleVariants.map((variant, index) =>
    shape({
      id: `style-variant-${index}`,
      style: variantStyle(variant, index),
    }),
  );
}

function containerStyleFor(
  variant: (typeof containerVariants)[number],
  index: number,
): Record<string, unknown> {
  return "position" in variant && variant.position === "static"
    ? { width: 60, height: 30, ...variant }
    : { ...positionFor(index * 2), width: 60, height: 30, ...variant };
}

function containerBoxes(): CommonNode[] {
  return containerVariants.map((variant, index) => {
    const style = containerStyleFor(variant, index);
    return box({ id: `container-variant-${index}`, style }).append(
      shape({
        id: `container-child-${index}`,
        style: { width: 12, height: 8, background: "#2563EB" },
      }),
    );
  });
}

function flexItemShapes(): CommonNode[] {
  return flexItemVariants.map((variant, index) =>
    shape({
      id: `flex-item-${index}`,
      style: { width: 16, height: 10, minWidth: 16, minHeight: 10, ...variant },
    }),
  );
}

function gridItemShapes(): CommonNode[] {
  return gridItemVariants.map((variant, index) =>
    shape({
      id: `grid-item-${index}`,
      style: { width: 16, height: 10, ...variant },
    }),
  );
}

function declarationNodes(): CommonNode[] {
  const style = {
    position: "absolute" as const,
    left: 600,
    top: 4,
    width: 120,
    height: 40,
  };
  return [
    shape({ id: "declaration-shape", style }),
    box({
      id: "declaration-box",
      style,
      morphKey: createMorphScope().handle("style-box"),
    }).append(
      shape({ id: "declaration-box-child", style: { width: 8, height: 8 } }),
    ),
    group({ id: "declaration-group", style }).append(
      shape({ id: "declaration-group-child", style: { width: 8, height: 8 } }),
    ),
    line({
      id: "declaration-line",
      from: { id: "style-line-anchor-a", port: "right" },
      to: { id: "style-line-anchor-b", port: "left" },
    }),
    image({ id: "declaration-image", src: png, style }),
    video({ id: "declaration-video", src: mp4, style }),
    audio({ id: "declaration-audio", src: wav, style }),
    table({
      id: "declaration-table",
      columns: [60, 60],
      style,
    }).append(
      row({ id: "declaration-row", style: { height: 20 } }).append(
        cell("A", { id: "declaration-cell-a" }),
        cell("B", { id: "declaration-cell-b" }),
      ),
    ),
    chart({
      id: "declaration-chart",
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [{ name: "S", values: [1, 2] }],
        },
      ],
      style,
    }),
    text(undefined, { id: "declaration-text", style }).append(
      paragraph(undefined, { id: "declaration-paragraph" }).append(
        span("Text", { id: "declaration-span" }),
      ),
    ),
    notes("Notes", { id: "declaration-notes", style: { fontSize: 10 } }),
    comment(
      { id: "declaration-comment", author: "Ada", initials: "AD" },
      "Comment",
    ),
  ];
}

function lineNodes(): CommonNode[] {
  return linePorts.map(([fromPort, toPort], index) =>
    line({
      id: `line-port-${index}`,
      from: { id: "style-line-anchor-a", port: fromPort },
      to: { id: "style-line-anchor-b", port: toPort },
      stroke: {
        color: "#0F172A",
        width: 1,
        style:
          index % 3 === 0 ? "solid" : index % 3 === 1 ? "dashed" : "dotted",
      },
    }),
  );
}

function linkNodes(): CommonNode[] {
  return linkVariants.map((variant, index) =>
    shape({
      id: `link-variant-${index}`,
      ...variant,
      style: positionFor(index + 40),
    }),
  );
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

function placeholderNode(): CommonNode {
  return placeholder({
    id: "declaration-placeholder",
    placeholder: "content",
    style: { position: "absolute", left: 20, top: 20, width: 200, height: 100 },
  });
}

/** Dense shared-vocabulary document cloned per capability by the author-value registry. */
export function buildStyleVocabularyDocument(): CommonNode {
  const master = slideMaster({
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
  }).append(slideLayout(layoutDefinition));
  return deck({ width: 1280, height: 720 }).append(
    master,
    slide({ id: "style-vocabulary-slide", layout: layoutDefinition }).append(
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
      ...styleShapes(),
      ...containerBoxes(),
      ...declarationNodes(),
      ...lineNodes(),
      ...linkNodes(),
      placeholderNode(),
      box({
        id: "style-flex-host",
        style: {
          display: "flex",
          flexDirection: "row",
          gap: 2,
          position: "absolute",
          left: 4,
          top: 360,
          width: 500,
          height: 40,
        },
      }).append(...flexItemShapes()),
      box({
        id: "style-baseline-host",
        style: {
          display: "flex",
          alignItems: "baseline",
          position: "absolute",
          left: 4,
          top: 330,
          width: 400,
          height: 24,
        },
      }).append(
        shape({
          id: "style-baseline-text-a",
          style: {
            width: 80,
            height: 20,
            fontFamily: authorItalicFont,
            fontSize: 12,
            verticalAlign: "top",
          },
        }).append(span("Baseline A", { id: "style-baseline-span-a" })),
        shape({
          id: "style-baseline-text-b",
          style: {
            width: 80,
            height: 20,
            alignSelf: "baseline",
            fontFamily: authorItalicFont,
            fontSize: 12,
            verticalAlign: "top",
          },
        }).append(span("Baseline B", { id: "style-baseline-span-b" })),
      ),
      box({
        id: "style-grid-host",
        style: {
          display: "grid",
          gridTemplateColumns: "40px 40px",
          gridAutoRows: "20px",
          position: "absolute",
          left: 4,
          top: 420,
          width: 300,
          height: 120,
        },
      }).append(...gridItemShapes()),
    ),
    slide({
      id: "style-color-map",
      colorMapOverride: { ...defaultColorMap, accent1: "dk1" },
    }),
    slide({
      id: "style-background-1001",
      style: { background: { ref: 1001 } },
    }),
    slide({
      id: "style-background-1002",
      style: { background: { ref: 1002 } },
    }),
    slide({
      id: "style-background-1003",
      style: { background: { ref: 1003 } },
    }),
  );
}

function reactStyleShapes() {
  return authorStyleVariants.map((variant, index) =>
    createElement(Shape, {
      key: `style-${index}`,
      id: `style-variant-${index}`,
      style: variantStyle(variant, index),
    }),
  );
}

function reactDeclarationNodes() {
  const style = {
    position: "absolute" as const,
    left: 600,
    top: 4,
    width: 120,
    height: 40,
  };
  return [
    createElement(Shape, { key: "shape", id: "declaration-shape", style }),
    createElement(
      Box,
      { key: "box", id: "declaration-box", style },
      createElement(Shape, {
        id: "declaration-box-child",
        style: { width: 8, height: 8 },
      }),
    ),
    createElement(
      Group,
      { key: "group", id: "declaration-group", style },
      createElement(Shape, {
        id: "declaration-group-child",
        style: { width: 8, height: 8 },
      }),
    ),
    createElement(Line, {
      key: "line",
      id: "declaration-line",
      from: { id: "style-line-anchor-a", port: "right" },
      to: { id: "style-line-anchor-b", port: "left" },
      style,
    }),
    createElement(Image, {
      key: "image",
      id: "declaration-image",
      src: png,
      style,
    }),
    createElement(Chart, {
      key: "chart",
      id: "declaration-chart",
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [{ name: "S", values: [1, 2] }],
        },
      ],
      style,
    }),
    createElement(Text, { key: "text", id: "declaration-text", style }, "Text"),
  ];
}

function reactLineNodes() {
  return linePorts.map(([fromPort, toPort], index) =>
    createElement(Line, {
      key: `line-${index}`,
      id: `line-port-${index}`,
      from: { id: "style-line-anchor-a", port: fromPort },
      to: { id: "style-line-anchor-b", port: toPort },
      stroke: {
        color: "#0F172A",
        width: 1,
        style:
          index % 3 === 0 ? "solid" : index % 3 === 1 ? "dashed" : "dotted",
      },
    }),
  );
}

function reactLinkNodes() {
  return linkVariants.map((variant, index) =>
    createElement(Shape, {
      key: `link-${index}`,
      id: `link-variant-${index}`,
      ...variant,
      style: positionFor(index + 40),
    }),
  );
}

function reactLayout() {
  return createElement(SlideLayout, { layout: layoutDefinition });
}

function reactDocument() {
  return createElement(
    Deck,
    { width: 1280, height: 720 },
    createElement(
      SlideMaster,
      {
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
      reactLayout(),
    ),
    createElement(
      Slide,
      { id: "style-vocabulary-slide", layout: layoutDefinition },
      createElement(Shape, {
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
        id: "style-line-anchor-b",
        style: {
          position: "absolute",
          left: 600,
          top: 40,
          width: 10,
          height: 10,
        },
      }),
      ...reactStyleShapes(),
      ...containerVariants.map((variant, index) =>
        createElement(
          Box,
          {
            key: `container-${index}`,
            id: `container-variant-${index}`,
            style: containerStyleFor(variant, index),
          },
          createElement(Shape, {
            id: `container-child-${index}`,
            style: { width: 12, height: 8, background: "#2563EB" },
          }),
        ),
      ),
      ...reactDeclarationNodes(),
      ...reactLineNodes(),
      ...reactLinkNodes(),
      createElement(Placeholder, {
        id: "declaration-placeholder",
        placeholder: "content",
        style: {
          position: "absolute",
          left: 20,
          top: 20,
          width: 200,
          height: 100,
        },
      }),
      createElement(
        Box,
        {
          id: "style-flex-host",
          style: {
            display: "flex",
            flexDirection: "row",
            gap: 2,
            position: "absolute",
            left: 4,
            top: 360,
            width: 500,
            height: 40,
          },
        },
        ...flexItemVariants.map((variant, index) =>
          createElement(Shape, {
            key: `flex-${index}`,
            id: `flex-item-${index}`,
            style: { width: 16, height: 10, ...variant },
          }),
        ),
      ),
      createElement(
        Box,
        {
          id: "style-grid-host",
          style: {
            display: "grid",
            gridTemplateColumns: "40px 40px",
            gridAutoRows: "20px",
            position: "absolute",
            left: 4,
            top: 420,
            width: 300,
            height: 120,
          },
        },
        ...gridItemVariants.map((variant, index) =>
          createElement(Shape, {
            key: `grid-${index}`,
            id: `grid-item-${index}`,
            style: { width: 16, height: 10, ...variant },
          }),
        ),
      ),
    ),
    createElement(Slide, {
      id: "style-background-1001",
      style: { background: { ref: 1001 } },
    }),
    createElement(Slide, {
      id: "style-background-1002",
      style: { background: { ref: 1002 } },
    }),
    createElement(Slide, {
      id: "style-background-1003",
      style: { background: { ref: 1003 } },
    }),
  );
}

/** One scenario per capability so every capability's own scenarios prove the shared vocabulary. */
export function buildStyleVocabularyScenario(
  capability: CapabilityScenario["capability"],
): CapabilityScenario {
  return {
    id: `style-vocabulary-${capability}`,
    capability,
    description:
      "Dense shared style and layout vocabulary authored through regular public declarations.",
    visualCheckpoints: ["The vocabulary pages render without preview errors."],
    nativeCheckpoints: [
      "Every authored style remains editable as a native object.",
    ],
    jsx: reactDocument,
    document: buildStyleVocabularyDocument,
    assert({ validation }) {
      assert.equal(validation.errors.length, 0);
    },
  };
}
