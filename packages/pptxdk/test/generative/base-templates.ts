/**
 * Minimal legal authoring templates for every public declaration and container context.
 *
 * The templates consume the public type tree extracted from the built `@officedk/pptxdk`
 * declarations. Each template exposes a pruned coverage model: only paths that the generator will
 * independently vary. The coverage certifier consumes the same model without importing this module
 * or the generator, so it can enumerate the theoretical tuple universe on its own.
 */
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
  spin,
  spinIn,
  spinOut,
  stretch,
  transitions,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
  type CommonNode,
  type OfficialCapabilityName,
} from "@officedk/pptxdk";
import type { DeckAuthorProps } from "@officedk/pptxdk/vanilla";
import {
  audio,
  box,
  cell,
  chart,
  comment,
  createMotionScopeHandle,
  dateTime,
  group,
  image,
  line,
  motionScope,
  notes,
  paragraph,
  placeholder,
  row,
  section,
  shape,
  slide,
  slideLayout,
  slideMaster,
  slideNumber,
  span,
  step,
  sub,
  sup,
  table,
  text,
  video,
} from "@officedk/pptxdk/vanilla";

import { extractPublicTypes } from "../public-type-extractor/extract-public-types.ts";
import {
  arrayBoundaryVariants,
  boundaryValuesForScalar,
  numberBoundaryValues,
  stringBoundaryValues,
} from "./boundary-values.ts";
import {
  deriveCoverageSlots,
  type CoverageTarget,
  type LayoutContext,
  type SlotDomain,
  type VariantDiscriminator,
} from "./coverage-certifier.ts";

/** One independently assignable property path and the values the generator may select. */
export type CoverageSlot = SlotDomain;

/** A generated case: target declaration props plus the surrounding legal document fragment. */
export type CaseFragment = {
  readonly props: Readonly<Record<string, unknown>>;
  readonly masters: readonly CommonNode[];
  readonly slides: readonly CommonNode[];
  readonly sections: readonly CommonNode[];
  readonly deckProps: DeckAuthorProps;
  /** Human-readable declaration summary used in failure reports. */
  readonly summary: string;
};

export type GenerationSpec = {
  readonly id: string;
  readonly declaration: string;
  readonly capability: OfficialCapabilityName;
  readonly target: CoverageTarget;
  readonly slots: readonly CoverageSlot[];
  /** A deck-level spec owns deck props, so it cannot share a batch with other cases. */
  readonly singleton: boolean;
  propsFor(
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Readonly<Record<string, unknown>>;
  build(assignments: ReadonlyMap<string, unknown>, index: number): CaseFragment;
};

const defaultDeckProps: DeckAuthorProps = { width: 1280, height: 720 };

// ---------------------------------------------------------------------------
// Type-tree path resolution and coverage-model construction
// ---------------------------------------------------------------------------

function parsePath(path: string): readonly string[] {
  const segments: string[] = [];
  let current = "";
  for (let index = 0; index < path.length; index += 1) {
    const character = path[index]!;
    if (character === ".") {
      if (current !== "") segments.push(current);
      current = "";
    } else if (character === "[") {
      if (current !== "") segments.push(current);
      current = "";
      const end = path.indexOf("]", index);
      if (end === -1) throw new Error(`Unclosed array index in path ${path}.`);
      segments.push(path.slice(index + 1, end));
      index = end;
    } else {
      current += character;
    }
  }
  if (current !== "") segments.push(current);
  return segments;
}

/**
 * Derives every discrete slot of a target from the compiler type tree and adds the target's
 * explicit slots. Scalar representatives live in the boundary sweep and in the explicit slots of
 * the few contexts where a numeric cross-axis is worth the combinatorial cost.
 */
export function coverageSlotsForTarget(
  surface: ReturnType<typeof extractPublicTypes>,
  target: CoverageTarget,
  explicit: readonly CoverageSlot[] = [],
): readonly CoverageSlot[] {
  const slots = new Map<string, CoverageSlot>();
  for (const slot of deriveCoverageSlots(surface, target)) {
    slots.set(slot.path, slot);
  }
  for (const slot of explicit) slots.set(slot.path, slot);
  return [...slots.values()].sort((left, right) =>
    left.path.localeCompare(right.path),
  );
}

// ---------------------------------------------------------------------------
// Value mutation helpers
// ---------------------------------------------------------------------------

function cloneValue<T>(value: T): T {
  if (value instanceof Uint8Array) return new Uint8Array(value) as T;
  if (value instanceof Date) return new Date(value.getTime()) as T;
  if (Array.isArray(value)) return value.map((item) => cloneValue(item)) as T;
  if (typeof value === "object" && value !== null) {
    const copy: Record<string, unknown> = {};
    for (const [key, item] of Object.entries(value))
      copy[key] = cloneValue(item);
    return copy as T;
  }
  return value;
}

export function applyAssignments(
  base: Readonly<Record<string, unknown>>,
  assignments: ReadonlyMap<string, unknown>,
): Record<string, unknown> {
  const props = cloneValue(base) as Record<string, unknown>;
  for (const [path, value] of assignments) {
    setValueAtPath(props, parsePath(path), cloneValue(value));
  }
  return props;
}

function setValueAtPath(
  target: Record<string, unknown>,
  segments: readonly string[],
  value: unknown,
): void {
  let current: Record<string, unknown> | unknown[] = target;
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]!;
    const last = index === segments.length - 1;
    const numeric = /^\d+$/u.test(segment);
    if (numeric) {
      if (!Array.isArray(current))
        throw new Error(`Path segment ${segment} expects an array.`);
      const position = Number(segment);
      if (last) {
        current[position] = value;
        return;
      }
      let next = current[position];
      if (typeof next !== "object" || next === null) {
        next = {};
        current[position] = next;
      }
      current = next as Record<string, unknown> | unknown[];
      continue;
    }
    if (Array.isArray(current))
      throw new Error(`Path segment ${segment} expects an object.`);
    if (last) {
      current[segment] = value;
      return;
    }
    let next = current[segment];
    if (typeof next !== "object" || next === null) {
      next = /^\d+$/u.test(segments[index + 1] ?? "") ? [] : {};
      current[segment] = next;
    }
    current = next as Record<string, unknown> | unknown[];
  }
}

// ---------------------------------------------------------------------------
// Fixtures and base props
// ---------------------------------------------------------------------------

/** Deterministic 1x1 PNG generated from fixed RGBA bytes. */
export const pngFixture = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
);

/** Minimal ISO-BMFF header accepted by the MP4 embedder. */
export const mp4Fixture = new Uint8Array(
  Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
);

/** 16 kHz mono PCM WAV header followed by silent samples. */
export const wavFixture = (() => {
  const bytes = new Uint8Array(128_044);
  bytes.set(
    Buffer.from(
      "5249464624f4010057415645666d74201000000001000100803e0000007d0000020010006461746100f40100",
      "hex",
    ),
  );
  return bytes;
})();

const canvasStyle = {
  position: "absolute" as const,
  left: 40,
  top: 40,
  width: 280,
  height: 160,
};

const canvasTextStyle = {
  ...canvasStyle,
  fontStyle: "normal" as const,
  fontWeight: "normal" as const,
  textDecoration: "none" as const,
  textTransform: "none" as const,
  textWrap: "normal" as const,
  verticalAlign: "middle" as const,
};

function uniqueId(specId: string, index: number): string {
  return `${specId}-${index}`;
}

function nodeSummary(
  declaration: string,
  props: Readonly<Record<string, unknown>>,
): string {
  return `${declaration} ${JSON.stringify(props).slice(0, 240)}`;
}

function createNodeSpec(options: {
  readonly id: string;
  readonly declaration: string;
  readonly capability: OfficialCapabilityName;
  readonly slotPaths: readonly string[];
  readonly layoutContext?: LayoutContext;
  readonly variantDiscriminator?: VariantDiscriminator;
  readonly presencePaths?: readonly string[];
  readonly explicitSlots?: readonly CoverageSlot[];
  readonly extraSlots?: readonly CoverageSlot[];
  readonly baseProps: Readonly<Record<string, unknown>>;
  readonly create: (
    props: Record<string, unknown>,
    index: number,
  ) => CommonNode;
  readonly wrap: (target: CommonNode, index: number) => readonly CommonNode[];
}): GenerationSpec {
  const target: CoverageTarget = {
    specId: options.id,
    declaration: options.declaration,
    scope: options.slotPaths,
    ...(options.layoutContext === undefined
      ? {}
      : { layoutContext: options.layoutContext }),
    ...(options.variantDiscriminator === undefined
      ? {}
      : { variantDiscriminator: options.variantDiscriminator }),
    ...(options.presencePaths === undefined
      ? {}
      : { presencePaths: options.presencePaths }),
    ...(options.extraSlots === undefined
      ? {}
      : { extraSlots: options.extraSlots }),
  };
  const slots = coverageSlotsForTarget(
    publicSurface,
    target,
    options.explicitSlots,
  );
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const props = applyAssignments(options.baseProps, assignments);
    if ("id" in options.baseProps) props["id"] = uniqueId(options.id, index);
    return props;
  };
  const spec: GenerationSpec = {
    id: options.id,
    declaration: options.declaration,
    capability: options.capability,
    target,
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      const targetNode = options.create(props, index);
      return {
        props,
        masters: [],
        slides: options.wrap(targetNode, index),
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary(options.declaration, props),
      };
    },
  };
  return spec;
}

function canvasSlide(
  target: CommonNode,
  index: number,
  specId: string,
): CommonNode {
  return slide({ id: `${specId}-slide-${index}` }).append(target);
}

function richTextSlide(
  target: CommonNode,
  index: number,
  specId: string,
): CommonNode {
  return slide({ id: `${specId}-slide-${index}` }).append(
    text(undefined, {
      id: `${specId}-host-${index}`,
      style: canvasStyle,
    }).append(
      paragraph(undefined, { id: `${specId}-host-p-${index}` }).append(target),
    ),
  );
}

function probeText(index: number, specId: string): CommonNode {
  return text(undefined, {
    id: `${specId}-text-${index}`,
    style: { width: 120, height: 24 },
  }).append(
    paragraph(undefined, { id: `${specId}-text-p-${index}` }).append(
      span("Box probe", { id: `${specId}-text-span-${index}` }),
    ),
  );
}

function layoutDefinition(id: string): ReturnType<typeof defineSlideLayout> {
  return defineSlideLayout({
    id,
    name: `Generated Layout ${id}`,
    type: "obj",
    preserve: true,
    placeholders: {
      content: {
        type: "obj",
        idx: 1,
        style: {
          position: "absolute",
          left: 64,
          top: 72,
          width: 512,
          height: 240,
        },
      },
    },
  });
}

// ---------------------------------------------------------------------------
// Declaration roots and concrete generation specs
// ---------------------------------------------------------------------------

const publicSurface = extractPublicTypes();

const chartStyle = {
  ...canvasStyle,
  width: 360,
  height: 220,
};

const chartGroups = {
  column: {
    kind: "column",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Revenue", values: [12, 24, 18] }],
  },
  bar: {
    kind: "bar",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Revenue", values: [12, 24, 18] }],
  },
  line: {
    kind: "line",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Growth", values: [12, 24, 18] }],
  },
  area: {
    kind: "area",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Growth", values: [12, 24, 18] }],
  },
  pie: {
    kind: "pie",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Share", values: [34, 33, 33] }],
  },
  doughnut: {
    kind: "doughnut",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Share", values: [34, 33, 33] }],
  },
  pieOfPie: {
    kind: "pieOfPie",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Share", values: [34, 33, 33] }],
  },
  barOfPie: {
    kind: "barOfPie",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Share", values: [34, 33, 33] }],
  },
  scatter: {
    kind: "scatter",
    data: { kind: "xy" },
    series: [{ name: "Samples", x: [1, 2, 3], y: [4, 2, 5] }],
  },
  bubble: {
    kind: "bubble",
    data: { kind: "xy" },
    series: [
      { name: "Samples", x: [1, 2, 3], y: [4, 2, 5], size: [10, 20, 30] },
    ],
  },
  radar: {
    kind: "radar",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    series: [{ name: "Profile", values: [4, 2, 5] }],
  },
  stock: {
    kind: "stock",
    data: { kind: "shared-categories", categories: ["A", "B", "C"] },
    high: { name: "High", values: [10, 12, 11] },
    low: { name: "Low", values: [4, 5, 3] },
    close: { name: "Close", values: [8, 9, 7] },
  },
} as const;

function chartSpec(options: {
  readonly id: string;
  readonly kind:
    | "column"
    | "line"
    | "pie"
    | "doughnut"
    | "pieOfPie"
    | "barOfPie"
    | "scatter"
    | "bubble"
    | "radar"
    | "stock";
  readonly kinds?: readonly string[];
  readonly slotPaths?: readonly string[];
}): GenerationSpec {
  const group = chartGroups[options.kind];
  const slots = options.slotPaths ?? [
    "displayBlanksAs",
    "legend.position",
    "style.align",
    "style.fontStyle",
  ];
  return createNodeSpec({
    id: options.id,
    declaration: "chart",
    capability: "chart",
    slotPaths: slots,
    extraSlots: [
      {
        path: "groups[0].kind",
        values: options.kinds ?? [group.kind],
      },
    ],
    baseProps: {
      id: "chart",
      legend: { position: "right" },
      style: chartStyle,
      groups: [group],
    },
    create: (props) => chart(props as never),
    wrap: (target, index) => [canvasSlide(target, index, options.id)],
  });
}

const canvas = (
  target: CommonNode,
  index: number,
  specId: string,
): CommonNode[] => [canvasSlide(target, index, specId)];

const flexHost = (
  target: CommonNode,
  index: number,
  specId: string,
): CommonNode[] => [
  slide({ id: `${specId}-slide-${index}` }).append(
    box({
      id: `${specId}-host-${index}`,
      style: {
        display: "flex",
        flexDirection: "row",
        position: "absolute",
        left: 32,
        top: 32,
        width: 480,
        height: 240,
        gap: 8,
        background: "#EFF6FF",
      },
    }).append(
      target,
      shape({
        id: `${specId}-sibling-${index}`,
        style: { width: 400, height: 40, background: "#059669" },
      }),
    ),
  ),
];

const flexGrowHost = (
  target: CommonNode,
  index: number,
  specId: string,
): CommonNode[] => [
  slide({ id: `${specId}-slide-${index}` }).append(
    box({
      id: `${specId}-host-${index}`,
      style: {
        display: "flex",
        flexDirection: "row",
        position: "absolute",
        left: 32,
        top: 32,
        width: 480,
        height: 240,
        gap: 8,
        background: "#EFF6FF",
      },
    }).append(
      target,
      shape({
        id: `${specId}-sibling-${index}`,
        style: { width: 200, height: 40, background: "#059669" },
      }),
    ),
  ),
];

const gridHost = (
  target: CommonNode,
  index: number,
  specId: string,
): CommonNode[] => [
  slide({ id: `${specId}-slide-${index}` }).append(
    box({
      id: `${specId}-host-${index}`,
      style: {
        display: "grid",
        gridTemplateColumns: "200px 200px",
        gridTemplateRows: "100px 100px",
        position: "absolute",
        left: 32,
        top: 32,
        width: 440,
        height: 220,
        gap: 8,
        background: "#EFF6FF",
      },
    }).append(target),
  ),
];

const shapeBase = {
  id: "shape",
  geometry: "rect",
  style: {
    ...canvasStyle,
    background: "#2563EB",
    border: { color: "#0F172A", width: 1, style: "solid" },
    textStroke: { color: "#0F172A", width: 1, style: "solid" },
    textShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
    boxShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
  },
};

const shapeSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "shape",
    declaration: "shape",
    capability: "shape",
    slotPaths: [
      "geometry",
      "style.align",
      "style.background",
      "style.border.color",
      "style.border.style",
      "style.color",
      "style.flipH",
      "style.flipV",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    layoutContext: "canvas",
    baseProps: shapeBase,
    create: (props) => shape(props as never),
    wrap: (target, index) => canvas(target, index, "shape"),
  }),
  createNodeSpec({
    id: "shape-flex-child",
    declaration: "shape",
    capability: "box",
    slotPaths: [
      "style.align",
      "style.background",
      "style.border.color",
      "style.border.style",
      "style.color",
      "style.flipH",
      "style.flipV",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    layoutContext: "flex-item",
    extraSlots: [
      { path: "style.flexShrink", values: [0, 2] },
      { path: "style.flexBasis", values: [0, 80] },
      { path: "style.opacity", values: [0.5, 0.9] },
    ],
    baseProps: {
      id: "shape",
      style: {
        width: 120,
        height: 80,
        background: "#2563EB",
        border: { color: "#0F172A", width: 1, style: "solid" },
        textStroke: { color: "#0F172A", width: 1, style: "solid" },
        textShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
        boxShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
      },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) => flexHost(target, index, "shape-flex-child"),
  }),
  createNodeSpec({
    id: "shape-flex-grow-child",
    declaration: "shape",
    capability: "box",
    slotPaths: ["style.flexGrow"],
    layoutContext: "flex-item",
    extraSlots: [{ path: "style.flexGrow", values: [0, 1] }],
    baseProps: {
      id: "shape",
      style: {
        width: 120,
        height: 80,
        background: "#2563EB",
      },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) =>
      flexGrowHost(target, index, "shape-flex-grow-child"),
  }),
  createNodeSpec({
    id: "shape-grid-child",
    declaration: "shape",
    capability: "box",
    slotPaths: [
      "style.align",
      "style.background",
      "style.border.color",
      "style.border.style",
      "style.color",
      "style.flipH",
      "style.flipV",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    layoutContext: "grid-item",
    extraSlots: [
      { path: "style.gridColumn", values: [1, 2] },
      { path: "style.gridRow", values: [1, 2] },
    ],
    baseProps: {
      id: "shape",
      style: {
        width: 120,
        height: 80,
        background: "#2563EB",
        border: { color: "#0F172A", width: 1, style: "solid" },
        textStroke: { color: "#0F172A", width: 1, style: "solid" },
        textShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
        boxShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
      },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) => gridHost(target, index, "shape-grid-child"),
  }),
];

const boxSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "box-block",
    declaration: "box",
    capability: "box",
    slotPaths: [
      "style.display",
      "style.background",
      "style.border.color",
      "style.border.style",
      "style.align",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    layoutContext: "block",
    baseProps: {
      id: "box",
      style: {
        display: "block",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { color: "#0F172A", width: 1, style: "solid" },
        textStroke: { color: "#0F172A", width: 1, style: "solid" },
        textShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
        boxShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
      },
    },
    create: (props, index) =>
      box(props as never).append(
        probeText(index, "box-block"),
        shape({
          id: "block-child",
          style: { width: 80, height: 40, background: "#2563EB" },
        }),
      ),
    wrap: (target, index) => canvas(target, index, "box-block"),
  }),
  createNodeSpec({
    id: "box-flex",
    declaration: "box",
    capability: "box",
    slotPaths: [
      "style.display",
      "style.flexDirection",
      "style.flexWrap",
      "style.justifyContent",
      "style.alignItems",
      "style.alignContent",
      "style.background",
      "style.border.color",
      "style.border.style",
      "style.align",
      "style.fontStyle",
    ],
    layoutContext: "flex-container",
    baseProps: {
      id: "box",
      style: {
        display: "flex",
        flexDirection: "row",
        flexWrap: "wrap",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { color: "#0F172A", width: 1, style: "solid" },
        textStroke: { color: "#0F172A", width: 1, style: "solid" },
        textShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
        boxShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
      },
    },
    create: (props, index) =>
      box(props as never).append(
        probeText(index, "box-flex"),
        shape({
          id: `flex-child-a-${index}`,
          style: { width: 280, height: 20, background: "#2563EB" },
        }),
        shape({
          id: `flex-child-b-${index}`,
          style: { width: 280, height: 80, background: "#059669" },
        }),
      ),
    wrap: (target, index) => canvas(target, index, "box-flex"),
  }),
  createNodeSpec({
    id: "box-grid",
    declaration: "box",
    capability: "box",
    slotPaths: [
      "style.display",
      "style.alignItems",
      "style.justifyItems",
      "style.background",
      "style.border.color",
      "style.border.style",
      "style.align",
      "style.fontStyle",
    ],
    layoutContext: "grid-container",
    explicitSlots: [
      { path: "style.gridAutoRows", values: ["80px", "1fr"] },
      { path: "style.rowGap", values: [0, 12] },
      { path: "style.columnGap", values: [0, 12] },
    ],
    baseProps: {
      id: "box",
      style: {
        display: "grid",
        gridTemplateColumns: "140px 140px",
        gridTemplateRows: "80px 80px",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { color: "#0F172A", width: 1, style: "solid" },
        textStroke: { color: "#0F172A", width: 1, style: "solid" },
        textShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
        boxShadow: { color: "#0F172A", blur: 2, angle: 45, distance: 2 },
      },
    },
    create: (props, index) =>
      box(props as never).append(
        probeText(index, "box-grid"),
        shape({
          id: `grid-child-a-${index}`,
          style: { width: 80, height: 50, background: "#2563EB" },
        }),
        shape({
          id: `grid-child-b-${index}`,
          style: { width: 80, height: 50, background: "#059669" },
        }),
        shape({
          id: `grid-child-c-${index}`,
          style: { width: 80, height: 50, background: "#D97706" },
        }),
        shape({
          id: `grid-child-d-${index}`,
          style: { width: 80, height: 50, background: "#7C3AED" },
        }),
        shape({
          id: `grid-child-e-${index}`,
          style: { width: 80, height: 50, background: "#DC2626" },
        }),
      ),
    wrap: (target, index) => canvas(target, index, "box-grid"),
  }),
];

const lineBaseProps = {
  id: "line",
  from: { id: "line-source", port: "right" },
  to: { id: "line-target", port: "left" },
  routing: "straight",
  stroke: { color: "#0F172A", width: 1 },
} as const;

function lineCaseSlide(
  target: CommonNode,
  index: number,
  specId: string,
): readonly CommonNode[] {
  return [
    slide({ id: `${specId}-slide-${index}` }).append(
      shape({
        id: "line-source",
        style: {
          position: "absolute",
          left: 40,
          top: 60,
          width: 40,
          height: 40,
          background: "#0F172A",
        },
      }),
      shape({
        id: "line-target",
        style: {
          position: "absolute",
          left: 360,
          top: 160,
          width: 40,
          height: 40,
          background: "#0F172A",
        },
      }),
      target,
    ),
  ];
}

/**
 * Narrow flip spec used by the certifier anti-mirror test. Two boolean slots make every pair
 * appear exactly once, so removing the generated `style.flipH` value must fail certification.
 */
export function buildShapeFlipCounterexampleSpec(): GenerationSpec {
  return createNodeSpec({
    id: "shape-flip",
    declaration: "shape",
    capability: "shape",
    slotPaths: ["style.flipH", "style.flipV"],
    layoutContext: "canvas",
    baseProps: {
      id: "shape",
      style: { ...canvasStyle, background: "#2563EB" },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) => canvas(target, index, "shape-flip"),
  });
}

/**
 * Narrow line-port spec used by the certifier counterexample test. Two slots make every pair
 * appear exactly once, so deleting one case removes exactly one observable tuple.
 */
export function buildLinePortCounterexampleSpec(): GenerationSpec {
  return createNodeSpec({
    id: "line-ports",
    declaration: "line",
    capability: "line",
    slotPaths: ["from.port", "to.port"],
    baseProps: lineBaseProps,
    create: (props) => line(props),
    wrap: (target, index) => lineCaseSlide(target, index, "line-ports"),
  });
}

const mediaSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "line",
    declaration: "line",
    capability: "line",
    slotPaths: [
      "routing",
      "from.port",
      "to.port",
      "stroke.color",
      "stroke.style",
      "stroke.startArrow",
      "stroke.endArrow",
    ],
    explicitSlots: [{ path: "stroke.width", values: [1, 3] }],
    baseProps: {
      id: "line",
      from: { id: "line-source", port: "right" },
      to: { id: "line-target", port: "left" },
      routing: "straight",
      stroke: { color: "#0F172A", width: 1 },
    },
    create: (props) => line(props),
    wrap: (target, index) => [
      slide({ id: `line-slide-${index}` }).append(
        shape({
          id: "line-source",
          style: {
            position: "absolute",
            left: 40,
            top: 60,
            width: 40,
            height: 40,
            background: "#0F172A",
          },
        }),
        shape({
          id: "line-target",
          style: {
            position: "absolute",
            left: 360,
            top: 160,
            width: 40,
            height: 40,
            background: "#0F172A",
          },
        }),
        target,
      ),
    ],
  }),
  createNodeSpec({
    id: "image",
    declaration: "image",
    capability: "image",
    slotPaths: [
      "fit",
      "crop.left",
      "crop.top",
      "style.opacity",
      "style.border.style",
    ],
    explicitSlots: [{ path: "alt", values: ["Probe image", "图片替代文本"] }],
    baseProps: {
      id: "image",
      src: pngFixture,
      fit: "contain",
      style: {
        ...canvasStyle,
        width: 240,
        height: 160,
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props) => image(props as never),
    wrap: (target, index) => canvas(target, index, "image"),
  }),
  createNodeSpec({
    id: "video",
    declaration: "video",
    capability: "video",
    slotPaths: ["fit", "loop", "muted", "autoPlay", "volume"],
    baseProps: {
      id: "video",
      src: mp4Fixture,
      style: { ...canvasStyle, width: 240, height: 140 },
    },
    create: (props) => video(props as never),
    wrap: (target, index) => canvas(target, index, "video"),
  }),
  createNodeSpec({
    id: "audio",
    declaration: "audio",
    capability: "audio",
    slotPaths: ["autoPlay", "loop", "muted", "hideDuringShow", "volume"],
    baseProps: {
      id: "audio",
      src: wavFixture,
      style: { position: "absolute", left: 40, top: 40 },
    },
    create: (props) => audio(props as never),
    wrap: (target, index) => canvas(target, index, "audio"),
  }),
];

const tableSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "table",
    declaration: "table",
    capability: "table",
    slotPaths: [
      "style.align",
      "style.background",
      "style.border.style",
      "style.fontStyle",
      "style.verticalAlign",
    ],
    baseProps: {
      id: "table",
      columns: [180, 180],
      style: {
        position: "absolute",
        left: 40,
        top: 40,
        width: 360,
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props, index) =>
      table(props as never).append(
        row({ id: `table-row-${index}`, style: { height: 48 } }).append(
          cell("Alpha", { id: `table-cell-a-${index}` }),
          cell("Beta", { id: `table-cell-b-${index}` }),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "table"),
  }),
  createNodeSpec({
    id: "row",
    declaration: "row",
    capability: "table",
    slotPaths: [
      "style.align",
      "style.background",
      "style.border.style",
      "style.fontStyle",
      "style.verticalAlign",
    ],
    baseProps: {
      id: "row",
      style: {
        height: 48,
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props, index) =>
      table({
        id: `row-table-${index}`,
        columns: [180, 180],
        style: { position: "absolute", left: 40, top: 40, width: 360 },
      }).append(
        row(props as never).append(
          cell("Alpha", { id: `row-cell-a-${index}` }),
          cell("Beta", { id: `row-cell-b-${index}` }),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "row"),
  }),
  createNodeSpec({
    id: "cell",
    declaration: "cell",
    capability: "table",
    slotPaths: [
      "style.align",
      "style.background",
      "style.border.style",
      "style.fontStyle",
      "style.verticalAlign",
    ],
    baseProps: {
      id: "cell",
      style: {
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props, index) =>
      table({
        id: `cell-table-${index}`,
        columns: [180, 180],
        style: { position: "absolute", left: 40, top: 40, width: 360 },
      }).append(
        row({ id: `cell-row-${index}`, style: { height: 48 } }).append(
          cell(props as never),
          cell("Beta", { id: `cell-neighbor-${index}` }),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "cell"),
  }),
];

const chartSpecs: readonly GenerationSpec[] = [
  chartSpec({
    id: "chart-column-bar",
    kind: "column",
    kinds: ["column", "bar"],
  }),
  chartSpec({
    id: "chart-line-area",
    kind: "line",
    kinds: ["line", "area"],
  }),
  chartSpec({
    id: "chart-pie-doughnut",
    kind: "pie",
    kinds: ["pie", "doughnut"],
  }),
  chartSpec({ id: "chart-scatter", kind: "scatter" }),
  chartSpec({ id: "chart-bubble", kind: "bubble" }),
  chartSpec({ id: "chart-radar", kind: "radar" }),
  chartSpec({
    id: "chart-stock",
    kind: "stock",
    slotPaths: ["style.align", "style.fontStyle"],
  }),
  chartSpec({ id: "chart-of-pie", kind: "pieOfPie" }),
  chartSpec({ id: "chart-bar-of-pie", kind: "barOfPie" }),
  createNodeSpec({
    id: "chart-data-table",
    declaration: "chart",
    capability: "chart",
    slotPaths: [
      "dataTable.showHorzBorder",
      "dataTable.showVertBorder",
      "dataTable.showOutline",
      "dataTable.showKeys",
    ],
    layoutContext: "canvas",
    baseProps: {
      id: "chart",
      legend: { position: "right" },
      style: chartStyle,
      dataTable: {
        showHorzBorder: true,
        showVertBorder: true,
        showOutline: true,
        showKeys: true,
      },
      groups: [chartGroups.column],
    },
    create: (props) => chart(props as never),
    wrap: (target, index) => canvas(target, index, "chart-data-table"),
  }),
  createNodeSpec({
    id: "chart-data-table-toggle",
    declaration: "chart",
    capability: "chart",
    slotPaths: ["legend.position"],
    layoutContext: "canvas",
    extraSlots: [
      { path: "dataTable", values: [false, true] },
      { path: "groups[0].kind", values: ["column", "line", "area"] },
    ],
    baseProps: {
      id: "chart",
      legend: { position: "right" },
      style: chartStyle,
      groups: [chartGroups.column],
    },
    create: (props) => chart(props as never),
    wrap: (target, index) => canvas(target, index, "chart-data-table-toggle"),
  }),
  createNodeSpec({
    id: "chart-details",
    declaration: "chart",
    capability: "chart",
    slotPaths: ["displayBlanksAs", "legend.position"],
    layoutContext: "canvas",
    extraSlots: [
      {
        path: "axes.value.majorTickMark",
        values: ["none", "in", "out", "cross"],
      },
      {
        path: "axes.value.minorTickMark",
        values: ["none", "in", "out", "cross"],
      },
      {
        path: "axes.value.tickLabelPosition",
        values: ["nextTo", "high", "low", "none"],
      },
      {
        path: "groups[0].dataLabels.position",
        values: ["center", "insideEnd", "outsideEnd"],
      },
      {
        path: "groups[0].series[0].dataLabels.position",
        values: ["center", "insideEnd", "outsideEnd"],
      },
      {
        path: "groups[0].series[0].marker.symbol",
        values: ["circle", "square", "diamond"],
      },
      { path: "legend.position", values: ["bottom", "left", "right", "top"] },
    ],
    baseProps: {
      id: "chart",
      legend: { position: "right" },
      style: chartStyle,
      axes: {
        category: { kind: "category", position: "bottom" },
        value: {
          kind: "value",
          position: "left",
          majorTickMark: "out",
          minorTickMark: "none",
          tickLabelPosition: "nextTo",
        },
      },
      groups: [
        {
          kind: "line",
          axes: { category: "category", value: "value" },
          data: { kind: "shared-categories", categories: ["A", "B", "C"] },
          series: [
            {
              name: "Growth",
              values: [12, 24, 18],
              marker: { symbol: "circle" },
              dataLabels: { position: "center" },
            },
          ],
          dataLabels: { position: "center" },
        },
      ],
    },
    create: (props) => chart(props as never),
    wrap: (target, index) => canvas(target, index, "chart-details"),
  }),
];

const textSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "text",
    declaration: "text",
    capability: "text",
    slotPaths: [
      "style.align",
      "style.color",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    baseProps: {
      id: "text",
      style: { ...canvasTextStyle },
    },
    create: (props, index) =>
      text(props as never).append(
        paragraph(undefined, { id: `text-p-${index}` }).append(
          span("Generated probe", { id: `text-span-${index}` }),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "text"),
  }),
  createNodeSpec({
    id: "paragraph",
    declaration: "paragraph",
    capability: "text",
    slotPaths: [
      "style.align",
      "style.color",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
    ],
    baseProps: { id: "paragraph" },
    create: (props, index) =>
      text(undefined, {
        id: `paragraph-text-${index}`,
        style: { ...canvasTextStyle },
      }).append(
        paragraph(props as never).append(
          span("Generated probe", { id: `paragraph-span-${index}` }),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "paragraph"),
  }),
  ...(
    [
      ["span", "span", "span"],
      ["sup", "sup", "sup"],
      ["sub", "sub", "sub"],
      ["slide-number", "slideNumber", "slideNumber"],
      ["date-time", "dateTime", "dateTime"],
    ] as const
  ).map(([id, factory, _kind]) =>
    createNodeSpec({
      id,
      declaration: id,
      capability: "text",

      slotPaths:
        id === "date-time"
          ? [
              "format",
              "style.color",
              "style.fontStyle",
              "style.fontWeight",
              "style.textDecoration",
              "style.textTransform",
            ]
          : [
              "style.color",
              "style.fontStyle",
              "style.fontWeight",
              "style.textDecoration",
              "style.textTransform",
            ],
      baseProps: { id },
      create: (props) => {
        if (factory === "span") return span("probe", props as never);
        if (factory === "sup") return sup("probe", props as never);
        if (factory === "sub") return sub("probe", props as never);
        if (factory === "slideNumber") return slideNumber(props);
        return dateTime(props);
      },
      wrap: (target, index) => [richTextSlide(target, index, id)],
    }),
  ),
  createNodeSpec({
    id: "notes",
    declaration: "notes",
    capability: "notes",
    slotPaths: [
      "style.align",
      "style.color",
      "style.fontStyle",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    baseProps: { id: "notes" },
    create: (props) => notes("Generated speaker notes", props as never),
    wrap: (target, index) => canvas(target, index, "notes"),
  }),
];

const annotationSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "comment",
    declaration: "comment",
    capability: "comment",
    slotPaths: ["position.x"],
    extraSlots: [
      { path: "author", values: ["Ada Lovelace", "Émile Zola"] },
      { path: "initials", values: ["AL", "EZ"] },
    ],
    baseProps: {
      id: "comment",
      author: "Ada Lovelace",
      initials: "AL",
      position: { x: 24, y: 24 },
    },
    create: (props) => comment(props as never, "Generated review comment"),
    wrap: (target, index) => canvas(target, index, "comment"),
  }),
  createNodeSpec({
    id: "group",
    declaration: "group",
    capability: "group",
    slotPaths: [
      "style.align",
      "style.color",
      "style.fontStyle",
      "style.textDecoration",
      "style.textTransform",
    ],
    baseProps: {
      id: "group",
      style: { ...canvasStyle },
    },
    create: (props, index) =>
      group(props as never).append(
        shape({
          id: `group-child-${index}`,
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 120,
            height: 80,
            background: "#2563EB",
          },
        }),
        text(undefined, {
          id: `group-text-${index}`,
          style: {
            position: "absolute",
            left: 0,
            top: 90,
            width: 240,
            height: 40,
          },
        }).append(
          paragraph(undefined, { id: `group-p-${index}` }).append(
            span("Group text", { id: `group-span-${index}` }),
          ),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "group"),
  }),
];

const pageSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "slide",
    declaration: "slide",
    capability: "masters",
    slotPaths: [
      "hidden",
      "showMasterShapes",
      "showMasterPlaceholderAnimations",
      "background",
      "advanceAfter",
    ],
    baseProps: { id: "slide", background: "#F8FAFC" },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-fade",
    declaration: "slide",
    capability: "transition",
    slotPaths: ["transition"],
    variantDiscriminator: { path: "transition", value: "fade" },
    extraSlots: [{ path: "transition.duration", values: [250, 750] }],
    baseProps: { id: "slide", transition: transitions.fade({ duration: 500 }) },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-strips",
    declaration: "slide",
    capability: "transition",
    slotPaths: ["transition.direction", "transition.duration"],
    explicitSlots: [
      { path: "transition.kind", values: ["strips"] },
      {
        path: "transition.direction",
        values: ["left", "right", "leftUp", "rightUp", "leftDown", "rightDown"],
      },
    ],
    baseProps: {
      id: "slide",
      transition: transitions.strips({ direction: "leftUp", duration: 500 }),
    },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-push",
    declaration: "slide",
    capability: "transition",
    slotPaths: ["transition.from", "transition.duration"],
    explicitSlots: [{ path: "transition.kind", values: ["push"] }],
    baseProps: {
      id: "slide",
      transition: transitions.push({ from: "left", duration: 500 }),
    },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-flip",
    declaration: "slide",
    capability: "transition",
    slotPaths: ["transition.direction", "transition.duration"],
    explicitSlots: [
      { path: "transition.kind", values: ["flip"] },
      {
        path: "transition.direction",
        values: ["left", "right", "leftUp", "rightUp", "leftDown", "rightDown"],
      },
    ],
    baseProps: {
      id: "slide",
      transition: transitions.flip({
        direction: "left",
        fallback: transitions.fade(),
      }),
    },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-morph",
    declaration: "slide",
    capability: "transition",
    slotPaths: ["transition.by", "transition.duration"],
    explicitSlots: [{ path: "transition.kind", values: ["morph"] }],
    baseProps: {
      id: "slide",
      transition: transitions.morph({
        by: "object",
        fallback: transitions.fade(),
      }),
    },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
];

const masterStyle = {
  align: "left" as const,
  fontStyle: "normal" as const,
  textDecoration: "none" as const,
  textTransform: "none" as const,
  textWrap: "normal" as const,
  verticalAlign: "middle" as const,
};

const colorMap = {
  bg1: "lt1",
  tx1: "dk1",
  bg2: "lt2",
  tx2: "dk2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
} as const;

function masterLayoutSpec(options: {
  readonly id: string;
  readonly declaration: "slide-master" | "slide-layout";
}): GenerationSpec {
  const isLayout = options.declaration === "slide-layout";
  const target: CoverageTarget = {
    specId: options.id,
    declaration: options.declaration,
    scope: isLayout
      ? [
          "type",
          "preserve",
          "showMasterShapes",
          "showMasterPlaceholderAnimations",
          "colorMapOverride.accent1",
          "colorMapOverride.bg1",
          "style.align",
          "style.fontStyle",
        ]
      : [
          "preserve",
          "headerFooter",
          "colorMap.accent1",
          "colorMap.bg1",
          "style.align",
          "style.fontStyle",
          "background",
        ],
    layoutContext: "canvas",
  };
  const slots = coverageSlotsForTarget(publicSurface, target);
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const base: Record<string, unknown> = isLayout
      ? {
          id: `layout-${index}`,
          name: `Generated Layout ${index}`,
          type: "obj",
          preserve: true,
          showMasterShapes: true,
          showMasterPlaceholderAnimations: true,
          headerFooter: {
            dateTime: false,
            footer: false,
            header: false,
            slideNumber: false,
          },
          colorMapOverride: { ...colorMap },
          style: { ...masterStyle },
        }
      : {
          id: `master-${index}`,
          name: `Generated Master ${index}`,
          preserve: true,
          headerFooter: {
            dateTime: false,
            footer: false,
            header: false,
            slideNumber: false,
          },
          colorMap: { ...colorMap },
          style: { ...masterStyle },
          background: "#F8FAFC",
        };
    return applyAssignments(base, assignments);
  };
  const spec: GenerationSpec = {
    id: options.id,
    declaration: options.declaration,
    capability: "masters",
    target,
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      const definition = defineSlideLayout({
        id: `generated-layout-${options.id}-${index}`,
        name: `Generated Layout ${index}`,
        type: "obj",
        preserve: true,
        ...(isLayout ? (props as object) : {}),
      });
      const sharedText = text(undefined, {
        id: `text-${options.id}-${index}`,
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 320,
          height: 60,
        },
      }).append(
        paragraph(undefined, { id: `p-${options.id}-${index}` }).append(
          span("Inherited style probe", {
            id: `span-${options.id}-${index}`,
          }),
        ),
      );
      const layoutNode = slideLayout(definition);
      const master = isLayout
        ? slideMaster({
            id: `master-${options.id}-${index}`,
            name: `Generated Master ${index}`,
            preserve: true,
          }).append(layoutNode.append(sharedText))
        : slideMaster(props as never).append(sharedText, layoutNode);
      const page = slide({
        id: `slide-${options.id}-${index}`,
        layout: definition,
      });
      return {
        props,
        masters: [master],
        slides: [page],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary(options.declaration, props),
      };
    },
  };
  return spec;
}

const masterSpecs: readonly GenerationSpec[] = [
  masterLayoutSpec({ id: "slide-master", declaration: "slide-master" }),
  masterLayoutSpec({ id: "slide-layout", declaration: "slide-layout" }),
];

function readValueAtPath(value: unknown, path: string): unknown {
  let current = value;
  for (const segment of parsePath(path)) {
    if (typeof current !== "object" || current === null) return undefined;
    if (/^\d+$/u.test(segment)) {
      if (!Array.isArray(current)) return undefined;
      current = current[Number(segment)];
    } else {
      current = (current as Readonly<Record<string, unknown>>)[segment];
    }
  }
  return current;
}

function generatedLayout(id: string): ReturnType<typeof defineSlideLayout> {
  return defineSlideLayout({
    id,
    name: `Generated Layout ${id}`,
    type: "obj",
    preserve: true,
  });
}

type ThemeFillPart = "fillStyles" | "bgFillStyles";

function themeFillSpec(options: {
  readonly id: string;
  readonly declaration: "slide-master" | "slide";
  readonly part: ThemeFillPart;
  readonly override: boolean;
}): GenerationSpec {
  const container = options.override ? "themeOverride" : "theme";
  const fillPath = `${container}.formatScheme.${options.part}[0]`;
  const target: CoverageTarget = {
    specId: options.id,
    declaration: options.declaration,
    scope: [fillPath],
    variantDiscriminator: { path: fillPath, value: "gradient" },
    presencePaths: [`${fillPath}.linear`, `${fillPath}.path`],
  };
  const slots = coverageSlotsForTarget(publicSurface, target);
  const baseTheme = (): Record<string, unknown> => ({
    formatScheme: {
      [options.part]: [
        {
          kind: "gradient",
          stops: [
            { position: 0, color: { color: "#2563EB" } },
            { position: 1, color: { color: "#059669" } },
          ],
          linear: { angle: 45 },
        },
      ],
    },
  });
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const base: Record<string, unknown> =
      options.declaration === "slide-master"
        ? {
            id: `theme-master-${index}`,
            name: `Generated Theme Master ${index}`,
            preserve: true,
            [container]: baseTheme(),
          }
        : { id: `theme-slide-${index}`, [container]: baseTheme() };
    const props = applyAssignments(base, assignments);
    const fill = readValueAtPath(props, fillPath) as
      | Record<string, unknown>
      | undefined;
    if (fill !== undefined) {
      if (typeof fill["linear"] === "boolean") {
        if (fill["linear"]) fill["linear"] = { angle: 45 };
        else delete fill["linear"];
      }
      if (typeof fill["path"] === "boolean") {
        if (fill["path"]) fill["path"] = { shape: "rect" };
        else delete fill["path"];
      }
    }
    return props;
  };
  const spec: GenerationSpec = {
    id: options.id,
    declaration: options.declaration,
    capability: "masters",
    target,
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      if (options.declaration === "slide-master") {
        const definition = generatedLayout(
          `theme-layout-${options.id}-${index}`,
        );
        const master = slideMaster(props as never).append(
          slideLayout(definition),
        );
        return {
          props,
          masters: [master],
          slides: [
            slide({
              id: `theme-slide-${options.id}-${index}`,
              layout: definition,
            }),
          ],
          sections: [],
          deckProps: defaultDeckProps,
          summary: nodeSummary(options.declaration, props),
        };
      }
      return {
        props,
        masters: [],
        slides: [slide(props as never)],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary(options.declaration, props),
      };
    },
  };
  return spec;
}

const themeSpecs: readonly GenerationSpec[] = [
  themeFillSpec({
    id: "theme-gradient-fill",
    declaration: "slide-master",
    part: "fillStyles",
    override: false,
  }),
  themeFillSpec({
    id: "theme-gradient-bg",
    declaration: "slide-master",
    part: "bgFillStyles",
    override: false,
  }),
  themeFillSpec({
    id: "theme-override-gradient-fill",
    declaration: "slide",
    part: "fillStyles",
    override: true,
  }),
  themeFillSpec({
    id: "theme-override-gradient-bg",
    declaration: "slide",
    part: "bgFillStyles",
    override: true,
  }),
];

type FooterSlot = "footer" | "dateTime" | "slideNumber";

function footerSlotValue(slot: FooterSlot): Record<string, unknown> {
  const style = {
    position: "absolute",
    left: 40,
    top: 40,
    width: 320,
    height: 30,
    fontStyle: "normal",
    fontWeight: "normal",
    textDecoration: "none",
    textTransform: "none",
    textWrap: "normal",
    verticalAlign: "middle",
  };
  if (slot === "dateTime") {
    return { visible: true, format: "datetime1", style };
  }
  if (slot === "footer") {
    return { visible: true, text: "Generated footer", style };
  }
  return { visible: true, style };
}

function footerPlaceholderSpec(options: {
  readonly id: string;
  readonly declaration: "slide-master" | "slide-layout" | "slide";
  readonly slot: FooterSlot;
}): GenerationSpec {
  const isSlide = options.declaration === "slide";
  const path = isSlide ? options.slot : `footerPlaceholders.${options.slot}`;
  const target: CoverageTarget = {
    specId: options.id,
    declaration: options.declaration,
    scope: [
      `${path}.visible`,
      `${path}.size`,
      `${path}.style.align`,
      `${path}.style.fontStyle`,
      `${path}.style.textDecoration`,
      ...(options.slot === "dateTime" ? [`${path}.format`] : []),
    ],
    layoutContext: "canvas",
  };
  const slots = coverageSlotsForTarget(publicSurface, target);
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const base: Record<string, unknown> = isSlide
      ? {
          id: `footer-slide-${index}`,
          [options.slot]: footerSlotValue(options.slot),
        }
      : {
          id: `footer-${options.id}-${index}`,
          name: `Generated Footer Owner ${index}`,
          preserve: true,
          footerPlaceholders: {
            [options.slot]: footerSlotValue(options.slot),
          },
        };
    return applyAssignments(base, assignments);
  };
  const spec: GenerationSpec = {
    id: options.id,
    declaration: options.declaration,
    capability: "footer-placeholder",
    target,
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      if (options.declaration === "slide") {
        return {
          props,
          masters: [],
          slides: [slide(props as never)],
          sections: [],
          deckProps: defaultDeckProps,
          summary: nodeSummary(options.declaration, props),
        };
      }
      const baseLayout = {
        id: `footer-layout-${options.id}-${index}`,
        name: `Generated Layout ${options.id}`,
        type: "obj" as const,
        preserve: true,
      };
      const definition =
        options.declaration === "slide-layout"
          ? defineSlideLayout({ ...baseLayout, ...(props as object) })
          : defineSlideLayout(baseLayout);
      const master = slideMaster({
        id: `footer-master-${options.id}-${index}`,
        name: `Generated Footer Master ${index}`,
        preserve: true,
        ...(options.declaration === "slide-master" ? (props as object) : {}),
      }).append(slideLayout(definition));
      return {
        props,
        masters: [master],
        slides: [
          slide({
            id: `footer-slide-${options.id}-${index}`,
            layout: definition,
          }),
        ],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary(options.declaration, props),
      };
    },
  };
  return spec;
}

const footerSpecs: readonly GenerationSpec[] = [
  footerPlaceholderSpec({
    id: "master-footer-placeholder",
    declaration: "slide-master",
    slot: "footer",
  }),
  footerPlaceholderSpec({
    id: "master-date-time-placeholder",
    declaration: "slide-master",
    slot: "dateTime",
  }),
  footerPlaceholderSpec({
    id: "layout-footer-placeholder",
    declaration: "slide-layout",
    slot: "footer",
  }),
  footerPlaceholderSpec({
    id: "layout-slide-number-placeholder",
    declaration: "slide-layout",
    slot: "slideNumber",
  }),
  footerPlaceholderSpec({
    id: "slide-footer-placeholder",
    declaration: "slide",
    slot: "footer",
  }),
  footerPlaceholderSpec({
    id: "slide-date-time-placeholder",
    declaration: "slide",
    slot: "dateTime",
  }),
  footerPlaceholderSpec({
    id: "slide-number-placeholder",
    declaration: "slide",
    slot: "slideNumber",
  }),
];

const ownerMotionTarget: CoverageTarget = {
  specId: "master-owner-motion",
  declaration: "slide-master",
  scope: ["motion"],
};
const ownerMotionSpec: GenerationSpec = (() => {
  const target = ownerMotionTarget;
  const slots = coverageSlotsForTarget(publicSurface, target);
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        id: `owner-motion-${index}`,
        name: `Generated Owner Motion ${index}`,
        preserve: true,
        motion: {
          steps: [
            {
              trigger: "click",
              effects: [
                { target: { spid: 2 }, effect: fade({ duration: 200 }) },
              ],
            },
          ],
        },
      },
      assignments,
    );
  return {
    id: "master-owner-motion",
    declaration: "slide-master",
    capability: "motion",
    target,
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      const definition = generatedLayout(`owner-motion-layout-${index}`);
      const master = slideMaster(props as never).append(
        shape({
          id: "owner-motion-target",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#2563EB",
          },
        }),
        slideLayout(definition),
      );
      return {
        props,
        masters: [master],
        slides: [
          slide({
            id: `owner-motion-slide-${index}`,
            layout: definition,
          }).append(
            shape({
              id: "owner-motion-shape",
              style: {
                position: "absolute",
                left: 40,
                top: 40,
                width: 120,
                height: 80,
                background: "#2563EB",
              },
            }),
          ),
        ],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("slide-master", props),
      };
    },
  };
})();

function entranceEffectForPreset(preset: string) {
  switch (preset) {
    case "appear":
      return appear();
    case "fade":
      return fade({ duration: 200 });
    case "floatDown":
      return floatDown({ duration: 200 });
    case "floatUp":
      return floatUp({ duration: 200 });
    case "fly":
      return fly({ from: "left", duration: 200 });
    case "spinIn":
      return spinIn({ duration: 200 });
    case "stretch":
      return stretch({ duration: 200 });
    case "wipe":
      return wipe({ from: "bottom", duration: 200 });
    case "zoom":
      return zoom({ duration: 200 });
    default:
      throw new Error(`Unsupported entrance preset ${JSON.stringify(preset)}.`);
  }
}

function emphasisEffectForPreset(preset: string) {
  switch (preset) {
    case "breathe":
      return breathe({ period: 1000, from: "#2563EB", to: "#059669" });
    case "fillColor":
      return fillColor({ from: "#2563EB", to: "#059669", duration: 300 });
    case "spin":
      return spin({ duration: 300 });
    default:
      throw new Error(`Unsupported emphasis preset ${JSON.stringify(preset)}.`);
  }
}

function exitEffectForPreset(preset: string) {
  switch (preset) {
    case "collapse":
      return collapse({ duration: 200 });
    case "disappear":
      return disappear();
    case "fadeOut":
      return fadeOut({ duration: 200 });
    case "floatOut":
      return floatOut({ duration: 200 });
    case "flyOut":
      return flyOut({ from: "right", duration: 200 });
    case "spinOut":
      return spinOut({ duration: 200 });
    case "wipeOut":
      return wipeOut({ from: "top", duration: 200 });
    case "zoomOut":
      return zoomOut({ duration: 200 });
    default:
      throw new Error(`Unsupported exit preset ${JSON.stringify(preset)}.`);
  }
}

const motionEffectTarget: CoverageTarget = {
  specId: "motion-effects",
  declaration: "shape",
  scope: ["enter.preset", "emphasis.preset", "exit.preset"],
};
const motionEffectSpec: GenerationSpec = (() => {
  const target = motionEffectTarget;
  const slots = coverageSlotsForTarget(publicSurface, target);
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const rawEnter = assignments.get("enter.preset");
    const rawEmphasis = assignments.get("emphasis.preset");
    const rawExit = assignments.get("exit.preset");
    const enterPreset = typeof rawEnter === "string" ? rawEnter : "fade";
    const emphasisPreset =
      typeof rawEmphasis === "string" ? rawEmphasis : "spin";
    const exitPreset = typeof rawExit === "string" ? rawExit : "fadeOut";
    const remaining = new Map(
      [...assignments].filter(
        ([path]) =>
          path !== "enter.preset" &&
          path !== "emphasis.preset" &&
          path !== "exit.preset",
      ),
    );
    return applyAssignments(
      {
        id: `motion-effects-${index}`,
        enter: entranceEffectForPreset(enterPreset),
        emphasis: emphasisEffectForPreset(emphasisPreset),
        exit: exitEffectForPreset(exitPreset),
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 160,
          height: 90,
          background: "#2563EB",
        },
      },
      remaining,
    );
  };
  return {
    id: "motion-effects",
    declaration: "shape",
    capability: "motion",
    target,
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      return {
        props,
        masters: [],
        slides: [
          slide({ id: `motion-effects-slide-${index}` }).append(
            shape(props as never),
          ),
        ],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("shape", props),
      };
    },
  };
})();

const structureSpecs: readonly GenerationSpec[] = (() => {
  const placeholderTarget: CoverageTarget = {
    specId: "placeholder",
    declaration: "placeholder",
    scope: ["style"],
    layoutContext: "canvas",
  };
  const placeholderSlots = coverageSlotsForTarget(
    publicSurface,
    placeholderTarget,
    [{ path: "style.opacity", values: [0.5, 0.9] }],
  );
  const placeholderPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const props = applyAssignments(
      {
        id: "placeholder",
        placeholder: "content",
        style: {
          position: "absolute",
          left: 64,
          top: 72,
          width: 512,
          height: 240,
          border: { color: "#0F172A", width: 1, style: "solid" },
        },
      },
      assignments,
    );
    props["id"] = `placeholder-${index}`;
    return props;
  };
  const placeholderSpec: GenerationSpec = {
    id: "placeholder",
    declaration: "placeholder",
    capability: "placeholder",
    target: placeholderTarget,
    slots: placeholderSlots,
    singleton: false,
    propsFor: placeholderPropsFor,
    build(assignments, index) {
      const props = placeholderPropsFor(assignments, index);
      const definition = layoutDefinition(`placeholder-layout-${index}`);
      const master = slideMaster({
        id: `placeholder-master-${index}`,
        name: `Placeholder Master ${index}`,
        preserve: true,
      }).append(slideLayout(definition));
      const page = slide({
        id: `placeholder-slide-${index}`,
        layout: definition,
      }).append(
        placeholder(props as never),
        shape({
          id: `placeholder-behind-${index}`,
          style: {
            position: "absolute",
            left: 64,
            top: 72,
            width: 512,
            height: 240,
            background: "#EFF6FF",
          },
        }),
      );
      return {
        props,
        masters: [master],
        slides: [page],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("placeholder", props),
      };
    },
  };

  const sectionTarget: CoverageTarget = {
    specId: "section",
    declaration: "section",
    scope: ["name"],
    extraSlots: [{ path: "name", values: ["Opening", "Приложение"] }],
  };
  const sectionPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
  ): Record<string, unknown> =>
    applyAssignments({ name: "Opening" }, assignments);
  const sectionSpec: GenerationSpec = {
    id: "section",
    declaration: "section",
    capability: "notes",
    target: sectionTarget,
    slots: coverageSlotsForTarget(publicSurface, sectionTarget),
    singleton: false,
    propsFor: (assignments) => sectionPropsFor(assignments),
    build(assignments, index) {
      const props = sectionPropsFor(assignments);
      const branch = section(props as never).append(
        slide({ id: `section-slide-${index}` }),
      );
      return {
        props,
        masters: [],
        slides: [],
        sections: [branch],
        deckProps: defaultDeckProps,
        summary: nodeSummary("section", props),
      };
    },
  };

  const deckTarget: CoverageTarget = {
    specId: "deck",
    declaration: "deck",
    scope: [
      "notesHeaderFooter.dateTime.format",
      "notesHeaderFooter.pageNumber",
      "handoutHeaderFooter.dateTime.format",
      "handoutHeaderFooter.pageNumber",
      "style.align",
      "style.fontStyle",
      "style.textDecoration",
    ],
  };
  const deckSlots = coverageSlotsForTarget(publicSurface, deckTarget);
  const deckPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        width: 1280,
        height: 720,
        title: "Generated deck",
        notesHeaderFooter: {
          dateTime: { format: "datetime1" },
          pageNumber: true,
          footer: "Confidential",
          header: "Deck header",
        },
        handoutHeaderFooter: {
          dateTime: { format: "datetime1" },
          pageNumber: true,
          footer: "Confidential",
          header: "Handout header",
        },
        style: { ...masterStyle },
      },
      assignments,
    );
  const deckSpec: GenerationSpec = {
    id: "deck",
    declaration: "deck",
    capability: "masters",
    target: deckTarget,
    slots: deckSlots,
    singleton: true,
    propsFor: (assignments) => deckPropsFor(assignments),
    build(assignments) {
      const props = deckPropsFor(assignments);
      return {
        props,
        masters: [],
        slides: [
          slide({ id: "deck-slide" }).append(
            text(undefined, {
              id: "deck-text",
              style: {
                position: "absolute",
                left: 40,
                top: 40,
                width: 320,
                height: 60,
              },
            }).append(
              paragraph(undefined, { id: "deck-p" }).append(
                span("Deck inherited style probe", { id: "deck-span" }),
              ),
            ),
          ),
        ],
        sections: [],
        deckProps: props,
        summary: nodeSummary("deck", props),
      };
    },
  };

  const motionScopeTarget: CoverageTarget = {
    specId: "motion-scope",
    declaration: "motion-scope",
    scope: ["mode"],
    extraSlots: [
      { path: "delay", values: [0, 120] },
      { path: "each", values: [100, 250] },
    ],
  };
  const motionScopeSlots = coverageSlotsForTarget(
    publicSurface,
    motionScopeTarget,
    [
      { path: "delay", values: [0, 120] },
      { path: "each", values: [100, 250] },
    ],
  );
  const motionScopePropsFor = (
    assignments: ReadonlyMap<string, unknown>,
  ): Record<string, unknown> =>
    applyAssignments({ mode: "parallel", delay: 0 }, assignments);
  const motionScopeSpec: GenerationSpec = {
    id: "motion-scope",
    declaration: "motion-scope",
    capability: "motion",
    target: motionScopeTarget,
    slots: motionScopeSlots,
    singleton: false,
    propsFor: (assignments) => motionScopePropsFor(assignments),
    build(assignments, index) {
      const props = motionScopePropsFor(assignments);
      const handle = createMotionScopeHandle();
      const scope = motionScope(handle, props as never).append(
        shape({
          id: `motion-shape-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 160,
            height: 90,
            background: "#2563EB",
          },
        }),
        shape({
          id: `motion-shape-b-${index}`,
          style: {
            position: "absolute",
            left: 220,
            top: 40,
            width: 160,
            height: 90,
            background: "#059669",
          },
        }),
      );
      const page = slide({ id: `motion-slide-${index}` }).append(
        step({ n: 1 }).append(scope),
      );
      return {
        props,
        masters: [],
        slides: [page],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("motion-scope", props),
      };
    },
  };

  const motionStepSpec = createNodeSpec({
    id: "motion-step",
    declaration: "motion-step",
    capability: "motion",
    slotPaths: ["n"],
    extraSlots: [{ path: "n", values: [1, 3] }],
    baseProps: { n: 1 },
    create: (props, index) =>
      step(props as never).append(
        shape({
          id: `motion-step-shape-${index}`,
          enter: fade({ duration: 200 }),
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 160,
            height: 90,
            background: "#2563EB",
          },
        }),
      ),
    wrap: (target, index) => [
      slide({ id: `motion-step-slide-${index}` }).append(
        target,
        step({ n: 2 }).append(
          shape({
            id: `motion-step-sibling-${index}`,
            enter: fade({ duration: 300 }),
            style: {
              position: "absolute",
              left: 220,
              top: 40,
              width: 160,
              height: 90,
              background: "#059669",
            },
          }),
        ),
      ),
    ],
  });

  return [
    placeholderSpec,
    sectionSpec,
    deckSpec,
    motionScopeSpec,
    motionStepSpec,
  ];
})();

/** Every generation spec in stable, deterministic order. */
export function buildGenerationSpecs(): readonly GenerationSpec[] {
  return Object.freeze([
    ...shapeSpecs,
    ...boxSpecs,
    ...mediaSpecs,
    ...tableSpecs,
    ...chartSpecs,
    ...textSpecs,
    ...annotationSpecs,
    ...pageSpecs,
    ...masterSpecs,
    ...themeSpecs,
    ...footerSpecs,
    ownerMotionSpec,
    motionEffectSpec,
    ...structureSpecs,
  ]);
}

/** Public declarations that intentionally have no authored generation surface. */
export const nonAuthoredDeclarationKinds = Object.freeze(["mount"]);

/** Asserts that every authored public declaration is represented by at least one spec. */
export function assertAuthoredDeclarationsCovered(
  specs: readonly GenerationSpec[],
): void {
  const covered = new Set(specs.map((spec) => spec.declaration));
  const missing = publicSurface.declarations
    .filter((declaration) => declaration.vanilla !== undefined)
    .map((declaration) => declaration.kind)
    .filter(
      (kind) =>
        !covered.has(kind) && !nonAuthoredDeclarationKinds.includes(kind),
    );
  if (missing.length > 0) {
    throw new Error(
      `No generation spec covers public declarations: ${missing.join(", ")}.`,
    );
  }
}

// ---------------------------------------------------------------------------
// Single-property perturbation probes
// ---------------------------------------------------------------------------

export type PerturbationProbeDefinition = {
  readonly id: string;
  readonly declaration: string;
  readonly path: string;
  readonly candidates: readonly unknown[];
  readonly base: () => CaseFragment;
  readonly perturb: (value: unknown) => CaseFragment;
};

/**
 * Non-default probes for every authored declaration and container mode. The perturbation oracle
 * decides whether each value rejects, changes output, or is a proven idempotent default synonym.
 */
export function buildPerturbationProbes(): readonly PerturbationProbeDefinition[] {
  const specs = new Map(buildGenerationSpecs().map((spec) => [spec.id, spec]));
  const probes = new Map<string, PerturbationProbeDefinition>();
  const probe = (
    specId: string,
    path: string,
    candidates: readonly unknown[],
  ): void => {
    const spec = specs.get(specId);
    if (spec === undefined) {
      throw new Error(`Unknown perturbation spec ${JSON.stringify(specId)}.`);
    }
    if (candidates.length === 0) return;
    const id = `${specId}:${path}`;
    probes.set(id, {
      id,
      declaration: spec.declaration,
      path,
      candidates,
      base: () => spec.build(new Map(), 0),
      perturb: (value) => spec.build(new Map([[path, value]]), 0),
    });
  };

  // Every slot the generator derives from the public type tree gets a perturbation probe. A newly
  // added public property therefore fails this oracle automatically if the solver or writer never
  // consumes it, without another hand-maintained probe list.
  for (const spec of specs.values()) {
    const baseProps = spec.propsFor(new Map(), 0);
    const presencePaths = new Set(spec.target.presencePaths ?? []);
    for (const slot of spec.slots) {
      if (presencePaths.has(slot.path)) continue;
      const baseValue = readValueAtPath(baseProps, slot.path);
      const distinct = slot.values.filter(
        (value) => canonicalValueKey(value) !== canonicalValueKey(baseValue),
      );
      if (distinct.length === 0) continue;
      const candidates =
        distinct.length <= 2
          ? distinct
          : [distinct[0]!, distinct[distinct.length - 1]!];
      probe(spec.id, slot.path, candidates);
    }
  }

  // Explicit probes cover the cross-mode layout matrix and values that intentionally live outside
  // a spec's t-way scope (for example block containers receiving flex or grid properties).

  // Container display modes and the cross-mode rejection matrix.
  probe("box-block", "style.display", ["flex", "grid"]);
  probe("box-block", "style.padding", [8]);
  probe("box-block", "style.flexDirection", ["column"]);
  probe("box-block", "style.gridTemplateColumns", ["120px 120px"]);
  probe("box-block", "style.gap", [8]);
  probe("box-flex", "style.flexDirection", ["column"]);
  probe("box-flex", "style.justifyContent", ["center", "space-between"]);
  probe("box-flex", "style.alignItems", ["center"]);
  probe("box-flex", "style.gap", [12]);
  probe("box-flex", "style.gridTemplateColumns", ["120px 120px"]);
  probe("box-grid", "style.gridTemplateColumns", ["120px 1fr"]);
  probe("box-grid", "style.gridTemplateRows", ["90px 90px"]);
  probe("box-grid", "style.justifyItems", ["center"]);
  probe("box-grid", "style.rowGap", [8]);
  probe("box-grid", "style.flexDirection", ["column"]);
  probe("box-grid", "style.alignItems", ["center", "flex-start"]);
  probe("shape-flex-child", "style.flexBasis", [80]);
  probe("shape-flex-child", "style.alignSelf", ["center"]);
  probe("shape-grid-child", "style.gridColumn", [2]);
  probe("shape-grid-child", "style.justifySelf", ["center"]);
  probe("shape", "style.flexGrow", [1]);

  // Footer override slots, master/layout placeholder slots, and bound native placeholders
  // (including under flex and grid parents) must reject cross-mode layout properties.
  probe("slide-footer-placeholder", "footer.style.display", [
    "flex",
    "grid",
    "none",
  ]);
  probe("slide-footer-placeholder", "footer.style.flexDirection", ["row"]);
  probe("slide-footer-placeholder", "footer.style.gridTemplateColumns", [
    "1fr",
  ]);
  probe("slide-footer-placeholder", "footer.style.position", ["relative"]);
  probe("slide-footer-placeholder", "footer.style.marginTop", [20]);
  probe("slide-date-time-placeholder", "dateTime.style.display", [
    "flex",
    "grid",
  ]);
  probe("slide-number-placeholder", "slideNumber.style.display", [
    "flex",
    "grid",
  ]);
  probe(
    "master-footer-placeholder",
    "footerPlaceholders.footer.style.display",
    ["flex", "grid"],
  );
  probe(
    "master-footer-placeholder",
    "footerPlaceholders.footer.style.flexDirection",
    ["row"],
  );
  probe(
    "master-footer-placeholder",
    "footerPlaceholders.footer.style.alignSelf",
    ["center"],
  );
  probe(
    "master-footer-placeholder",
    "footerPlaceholders.footer.style.position",
    ["relative"],
  );
  probe(
    "layout-footer-placeholder",
    "footerPlaceholders.footer.style.display",
    ["flex", "grid"],
  );
  probe(
    "layout-footer-placeholder",
    "footerPlaceholders.footer.style.justifyContent",
    ["center"],
  );
  probe(
    "layout-footer-placeholder",
    "footerPlaceholders.footer.style.gridTemplateColumns",
    ["1fr"],
  );
  probe(
    "layout-footer-placeholder",
    "footerPlaceholders.footer.style.position",
    ["relative"],
  );
  probe("placeholder", "style.display", ["flex", "grid"]);
  probe("placeholder", "style.flexGrow", [1]);
  probe("placeholder", "style.gridColumn", [2]);
  probe("placeholder", "style.alignSelf", ["center"]);
  probe("placeholder", "style.margin", [8]);

  const registerCustomProbe = (
    definition: PerturbationProbeDefinition,
  ): void => {
    probes.set(definition.id, definition);
  };

  const masterSlotFragment = (
    overrideStyle: Readonly<Record<string, unknown>>,
  ): CaseFragment => {
    const slotStyle = {
      position: "absolute" as const,
      left: 32,
      top: 24,
      width: 400,
      height: 64,
      ...overrideStyle,
    };
    const definition = generatedLayout("master-slot-probe-layout");
    const master = slideMaster({
      id: "master-slot-probe",
      name: "Master Slot Probe",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: slotStyle,
        },
      },
    }).append(slideLayout(definition));
    return {
      props: { placeholders: { title: { style: slotStyle } } },
      masters: [master],
      slides: [slide({ id: "master-slot-probe-slide", layout: definition })],
      sections: [],
      deckProps: defaultDeckProps,
      summary: `slide-master placeholders.title.style ${JSON.stringify(overrideStyle)}`,
    };
  };
  for (const [key, candidates] of [
    ["display", ["flex", "grid", "block"]],
    ["flexDirection", ["row"]],
    ["gridTemplateColumns", ["1fr"]],
    ["position", ["relative"]],
    ["margin", [8]],
  ] as const) {
    registerCustomProbe({
      id: `slide-master-placeholder-slot:placeholders.title.style.${key}`,
      declaration: "slide-master",
      path: `placeholders.title.style.${key}`,
      candidates,
      base: () => masterSlotFragment({}),
      perturb: (value) => masterSlotFragment({ [key]: value }),
    });
  }

  const layoutSlotFragment = (
    overrideStyle: Readonly<Record<string, unknown>>,
  ): CaseFragment => {
    const slotStyle = {
      position: "absolute" as const,
      left: 32,
      top: 32,
      width: 240,
      height: 120,
      ...overrideStyle,
    };
    const definition = defineSlideLayout({
      id: "layout-slot-probe-layout",
      name: "Layout Slot Probe",
      type: "obj",
      preserve: true,
      placeholders: {
        content: {
          type: "obj",
          idx: 1,
          style: slotStyle as never,
        },
      },
    });
    const master = slideMaster({
      id: "layout-slot-probe-master",
      name: "Layout Slot Probe Master",
      preserve: true,
    }).append(slideLayout(definition));
    return {
      props: { placeholders: { content: { style: slotStyle } } },
      masters: [master],
      slides: [slide({ id: "layout-slot-probe-slide", layout: definition })],
      sections: [],
      deckProps: defaultDeckProps,
      summary: `slide-layout placeholders.content.style ${JSON.stringify(overrideStyle)}`,
    };
  };
  for (const [key, candidates] of [
    ["display", ["flex", "grid", "block"]],
    ["flexDirection", ["row"]],
    ["gridTemplateColumns", ["1fr"]],
    ["position", ["relative"]],
    ["margin", [8]],
  ] as const) {
    registerCustomProbe({
      id: `slide-layout-placeholder-slot:placeholders.content.style.${key}`,
      declaration: "slide-layout",
      path: `placeholders.content.style.${key}`,
      candidates,
      base: () => layoutSlotFragment({}),
      perturb: (value) => layoutSlotFragment({ [key]: value }),
    });
  }

  const boundPlaceholderContainerFragment = (
    parentMode: "flex" | "grid",
    overrideStyle: Readonly<Record<string, unknown>>,
  ): CaseFragment => {
    const definition = layoutDefinition(
      `bound-placeholder-${parentMode}-layout`,
    );
    const master = slideMaster({
      id: `bound-placeholder-${parentMode}-master`,
      name: `Bound Placeholder ${parentMode} Master`,
      preserve: true,
    }).append(slideLayout(definition));
    const parentStyle =
      parentMode === "flex"
        ? { display: "flex" as const, flexDirection: "row" as const }
        : {
            display: "grid" as const,
            gridTemplateColumns: "1fr 1fr",
          };
    const placeholderStyle = {
      position: "absolute" as const,
      left: 64,
      top: 72,
      width: 512,
      height: 240,
      ...overrideStyle,
    };
    const page = slide({
      id: `bound-placeholder-${parentMode}-slide`,
      layout: definition,
      style: parentStyle,
    }).append(
      placeholder({
        id: `bound-placeholder-${parentMode}`,
        placeholder: "content",
        style: placeholderStyle,
      }),
    );
    return {
      props: { placeholder: "content", style: placeholderStyle },
      masters: [master],
      slides: [page],
      sections: [],
      deckProps: defaultDeckProps,
      summary: `placeholder (${parentMode} parent) ${JSON.stringify(overrideStyle)}`,
    };
  };
  for (const [parentMode, entries] of [
    [
      "flex",
      [
        ["flexGrow", [1]],
        ["alignSelf", ["center"]],
        ["display", ["flex"]],
        ["marginTop", [20]],
      ],
    ],
    [
      "grid",
      [
        ["gridColumn", [2]],
        ["justifySelf", ["center"]],
        ["display", ["grid"]],
        ["marginTop", [20]],
      ],
    ],
  ] as const) {
    for (const [key, candidates] of entries) {
      registerCustomProbe({
        id: `placeholder-${parentMode}-parent:style.${key}`,
        declaration: "placeholder",
        path: `style.${key}`,
        candidates,
        base: () => boundPlaceholderContainerFragment(parentMode, {}),
        perturb: (value) =>
          boundPlaceholderContainerFragment(parentMode, { [key]: value }),
      });
    }
  }
  // Canvas primitives.
  probe("shape", "geometry", ["ellipse", "roundRect"]);
  probe("shape", "style.opacity", [0.4]);
  probe("shape", "style.background", ["#059669", "accent2"]);
  probe("shape", "style.border.style", ["dashed"]);
  probe("shape", "style.rotate", [15]);
  probe("shape", "style.flipH", [true]);
  probe("shape", "style.borderRadius", [12]);
  probe("line", "routing", ["curved", "elbow"]);
  probe("line", "from.port", ["left", "top"]);
  probe("line", "to.port", ["bottom", "right"]);
  probe("line", "stroke.style", ["dashed"]);
  probe("line", "stroke.width", [3]);
  probe("line", "stroke.color", ["#2563EB", "accent2"]);
  probe("line", "stroke.startArrow", ["arrow"]);
  probe("image", "fit", ["cover", "fill"]);
  probe("image", "crop.left", [0.25]);
  probe("image", "alt", ["替代文本"]);
  probe("image", "style.opacity", [0.6]);
  probe("video", "fit", ["cover"]);
  probe("video", "loop", [true]);
  probe("video", "muted", [true]);
  probe("video", "autoPlay", [true]);
  probe("video", "volume", [0.5]);
  probe("audio", "autoPlay", [true]);
  probe("audio", "loop", [true]);
  probe("audio", "muted", [true]);
  probe("audio", "hideDuringShow", [true]);
  probe("audio", "volume", [0.5]);
  // Table structure.
  probe("table", "style.align", ["center"]);
  probe("table", "style.fontStyle", ["italic"]);
  probe("table", "style.background", ["#EFF6FF"]);
  probe("row", "style.align", ["center"]);
  probe("row", "style.background", ["#EFF6FF"]);
  probe("row", "style.border.style", ["dashed"]);
  probe("cell", "style.align", ["center"]);
  probe("cell", "style.verticalAlign", ["top", "bottom"]);
  probe("cell", "style.background", ["#EFF6FF"]);
  probe("cell", "style.border.style", ["dashed"]);
  // Chart variants.
  probe("chart-column-bar", "legend.position", ["bottom"]);
  probe("chart-column-bar", "displayBlanksAs", ["span"]);
  probe("chart-column-bar", "style.fontStyle", ["italic"]);
  probe("chart-column-bar", "groups[0].kind", ["bar"]);
  probe("chart-column-bar", "dataTable", [false, true]);
  probe("chart-line-area", "groups[0].kind", ["area"]);
  probe("chart-line-area", "legend.position", ["top"]);
  probe("chart-pie-doughnut", "groups[0].kind", ["doughnut"]);
  probe("chart-pie-doughnut", "legend.position", ["bottom"]);
  probe("chart-pie-doughnut", "dataTable", [true]);
  probe("chart-scatter", "style.fontStyle", ["italic"]);
  probe("chart-scatter", "dataTable", [true]);
  probe("chart-bubble", "style.fontStyle", ["italic"]);
  probe("chart-radar", "style.fontStyle", ["italic"]);
  probe("chart-stock", "style.fontStyle", ["italic"]);
  // Rich text.
  probe("text", "style.align", ["center"]);
  probe("text", "style.color", ["#059669"]);
  probe("text", "style.fontStyle", ["italic"]);
  probe("text", "style.fontWeight", ["bold"]);
  probe("text", "style.textDecoration", ["underline"]);
  probe("text", "style.textTransform", ["uppercase"]);
  probe("text", "style.textWrap", ["nowrap"]);
  probe("text", "style.verticalAlign", ["bottom"]);
  probe("paragraph", "style.align", ["center"]);
  probe("paragraph", "style.color", ["#059669"]);
  probe("paragraph", "style.fontStyle", ["italic"]);
  probe("span", "style.color", ["#059669"]);
  probe("span", "style.fontStyle", ["italic"]);
  probe("span", "style.textDecoration", ["underline"]);
  probe("sup", "style.color", ["#059669"]);
  probe("sub", "style.color", ["#059669"]);
  probe("slide-number", "style.color", ["#059669"]);
  probe("date-time", "format", ["datetime5", "datetimeFigureOut"]);
  probe("date-time", "style.color", ["#059669"]);
  probe("notes", "style.align", ["center"]);
  probe("notes", "style.fontStyle", ["italic"]);
  // Annotations and grouping.
  probe("comment", "author", ["Émile Zola"]);
  probe("comment", "initials", ["EZ"]);
  probe("comment", "position.x", [48]);
  probe("group", "style.align", ["center"]);
  probe("group", "style.color", ["#059669"]);
  probe("group", "style.fontStyle", ["italic"]);
  // Page, master, layout, placeholder, and deck declarations.
  probe("slide", "hidden", [true]);
  probe("slide", "showMasterShapes", [false]);
  probe("slide", "background", ["#059669", "accent2"]);
  probe("slide", "advanceAfter", [2500]);
  probe("slide", "transition", [transitions.fade({ duration: 400 })]);
  probe("slide-master", "preserve", [false]);
  probe("slide-master", "headerFooter.footer", [true]);
  probe("slide-master", "colorMap.accent1", ["accent2"]);
  probe("slide-master", "style.fontStyle", ["italic"]);
  probe("slide-master", "background", ["#059669"]);
  probe("slide-master", "transition", [transitions.fade({ duration: 400 })]);
  probe("slide-layout", "type", ["title"]);
  probe("slide-layout", "preserve", [false]);
  probe("slide-layout", "showMasterShapes", [false]);
  probe("slide-layout", "colorMapOverride.accent1", ["accent2"]);
  probe("slide-layout", "style.fontStyle", ["italic"]);
  probe("slide-layout", "transition", [transitions.fade({ duration: 400 })]);
  probe("placeholder", "style.background", ["#EFF6FF"]);
  probe("placeholder", "style.opacity", [0.6]);
  probe("placeholder", "style.border.style", ["dashed"]);
  probe("deck", "width", [1024]);
  probe("deck", "height", [540]);
  probe("deck", "title", ["Perturbed deck"]);
  probe("deck", "style.align", ["center"]);
  probe("deck", "notesHeaderFooter.dateTime.format", ["datetime5"]);
  probe("deck", "notesHeaderFooter.pageNumber", [false]);
  probe("section", "name", ["Appendix"]);
  probe("motion-scope", "delay", [50]);
  probe("motion-scope", "each", [200]);
  probe("motion-step", "n", [3]);

  return Object.freeze(
    [...probes.values()].sort((left, right) => left.id.localeCompare(right.id)),
  );
}

function canonicalValueKey(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

// ---------------------------------------------------------------------------
// Standard boundary probes
// ---------------------------------------------------------------------------

export type BoundaryProbeDefinition = {
  readonly id: string;
  readonly declaration: string;
  readonly path: string;
  readonly candidates: readonly unknown[];
  readonly build: (value: unknown) => CaseFragment;
};

/** Standard boundary probes crossing every scalar domain and array cardinality. */
export function buildBoundaryProbes(): readonly BoundaryProbeDefinition[] {
  const specs = new Map(buildGenerationSpecs().map((spec) => [spec.id, spec]));
  const probe = (
    specId: string,
    path: string,
    candidates: readonly unknown[],
  ): BoundaryProbeDefinition => {
    const spec = specs.get(specId);
    if (spec === undefined) {
      throw new Error(`Unknown boundary spec ${JSON.stringify(specId)}.`);
    }
    return {
      id: `${specId}:${path}`,
      declaration: spec.declaration,
      path,
      candidates,
      build: (value) => spec.build(new Map([[path, value]]), 0),
    };
  };
  const lengthCandidates = [
    ...numberBoundaryValues,
    ...boundaryValuesForScalar("px-length"),
    ...boundaryValuesForScalar("pt-length"),
  ];
  const lineHeightCandidates = [
    ...numberBoundaryValues,
    ...boundaryValuesForScalar("px-length"),
    ...boundaryValuesForScalar("pt-length"),
    ...boundaryValuesForScalar("percent-length"),
  ];
  const chartGroup = {
    kind: "column",
    data: { kind: "shared-categories", categories: ["A", "B"] },
    series: [{ name: "Boundary", values: [1, 2] }],
  } as const;

  return Object.freeze([
    probe("shape", "style.width", numberBoundaryValues),
    probe("shape", "style.rotate", numberBoundaryValues),
    probe("shape", "style.opacity", numberBoundaryValues),
    probe("shape", "style.fontSize", lengthCandidates),
    probe("shape", "style.background", boundaryValuesForScalar("hex-color")),
    probe("shape", "style.borderRadius", numberBoundaryValues),
    probe("box-block", "style.width", numberBoundaryValues),
    probe("box-flex", "style.gap", numberBoundaryValues),
    probe("box-block", "style.padding", numberBoundaryValues),
    probe("line", "stroke.width", numberBoundaryValues),
    probe("line", "stroke.color", boundaryValuesForScalar("hex-color")),
    probe("line", "routing", stringBoundaryValues),
    probe("image", "alt", stringBoundaryValues),
    probe("image", "crop.left", numberBoundaryValues),
    probe("video", "volume", numberBoundaryValues),
    probe("audio", "volume", numberBoundaryValues),
    probe("table", "columns", arrayBoundaryVariants(180, 180, 180)),
    probe("table", "style.width", numberBoundaryValues),
    probe("text", "style.fontSize", lengthCandidates),
    probe("text", "style.lineHeight", lineHeightCandidates),
    probe("text", "style.letterSpacing", numberBoundaryValues),
    probe("text", "style.color", boundaryValuesForScalar("hex-color")),
    probe("text", "style.align", stringBoundaryValues),
    probe("slide", "advanceAfter", numberBoundaryValues),
    probe("slide", "background", boundaryValuesForScalar("hex-color")),
    probe("slide-master", "background", boundaryValuesForScalar("hex-color")),
    probe("slide-layout", "type", stringBoundaryValues),
    probe("placeholder", "style.width", numberBoundaryValues),
    probe("chart-column-bar", "style.width", numberBoundaryValues),
    probe(
      "chart-column-bar",
      "groups",
      arrayBoundaryVariants(chartGroup, chartGroup, chartGroup),
    ),
    probe("deck", "width", numberBoundaryValues),
    probe("deck", "height", numberBoundaryValues),
    probe("deck", "title", stringBoundaryValues),
  ]);
}
