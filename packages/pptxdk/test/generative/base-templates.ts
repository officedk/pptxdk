/**
 * Minimal legal authoring templates for every public declaration, layout context, and `*Options` bag.
 *
 * There is no hand-picked `slotPaths` whitelist here: every discrete slot of every public component
 * and every public `*Options` bag enters the `t`-way space directly from `deriveCoverageSlots` /
 * `deriveOptionSlots`, and the independent coverage certifier verifies surface completeness against
 * the compiler-extracted public type tree.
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

import {
  extractPublicTypes,
  type PublicTypeSurface,
} from "../public-type-extractor/extract-public-types.ts";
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
  type OpaquePropertyExemption,
  type OptionCoverageTarget,
  type SlotDomain,
  type VariantDiscriminator,
} from "./coverage-certifier.ts";
import type {
  DefaultSynonym,
  PerturbationProbe,
} from "./perturbation-oracle.ts";

/** One independently assignable property path and the complete values the generator may select. */
export type CoverageSlot = SlotDomain;

/** A generated case: target declaration props plus the surrounding legal document fragment. */
export type CaseFragment = {
  readonly props: Readonly<Record<string, unknown>>;
  /** Authoring `id` of the single node whose properties this case certifies. */
  readonly targetId?: string;
  readonly masters: readonly CommonNode[];
  /** Slide layouts that can share one batch-level `SlideMaster` to avoid per-case master overhead. */
  readonly sharedMasterLayouts?: readonly CommonNode[];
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
  /** Complete discrete domain derived from the public type surface. */
  readonly slots: readonly CoverageSlot[];
  /** A deck-level spec owns deck props, so it cannot share a batch with other cases. */
  readonly singleton: boolean;
  targetIdFor(index: number): string | undefined;
  propsFor(
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Readonly<Record<string, unknown>>;
  build(assignments: ReadonlyMap<string, unknown>, index: number): CaseFragment;
};

const defaultDeckProps: DeckAuthorProps = { width: 1280, height: 720 };

// ---------------------------------------------------------------------------
// Path resolution and value assignment helpers
// ---------------------------------------------------------------------------

type PathSegment = {
  readonly key: string;
  readonly arrayIndex: boolean;
};

function parsePath(path: string): readonly PathSegment[] {
  const segments: PathSegment[] = [];
  let current = "";
  for (let index = 0; index < path.length; index += 1) {
    const character = path[index]!;
    if (character === ".") {
      if (current !== "") segments.push({ key: current, arrayIndex: false });
      current = "";
    } else if (character === "[") {
      if (current !== "") segments.push({ key: current, arrayIndex: false });
      current = "";
      const end = path.indexOf("]", index);
      if (end === -1) throw new Error(`Unclosed array index in path ${path}.`);
      segments.push({ key: path.slice(index + 1, end), arrayIndex: true });
      index = end;
    } else {
      current += character;
    }
  }
  if (current !== "") segments.push({ key: current, arrayIndex: false });
  return segments;
}

function readValueAtPath(value: unknown, path: string): unknown {
  let current = value;
  for (const segment of parsePath(path)) {
    if (typeof current !== "object" || current === null) return undefined;
    if (segment.arrayIndex) {
      if (!Array.isArray(current)) return undefined;
      current = current[Number(segment.key)];
    } else {
      current = (current as Readonly<Record<string, unknown>>)[segment.key];
    }
  }
  return current;
}

function deleteValueAtPath(
  target: Record<string, unknown>,
  path: string,
): void {
  const segments = parsePath(path);
  if (segments.length === 0) return;
  let current: unknown = target;
  for (let index = 0; index < segments.length - 1; index += 1) {
    const segment = segments[index]!;
    if (typeof current !== "object" || current === null) return;
    current = segment.arrayIndex
      ? (current as unknown[])[Number(segment.key)]
      : (current as Record<string, unknown>)[segment.key];
  }
  if (typeof current !== "object" || current === null) return;
  const last = segments[segments.length - 1]!;
  if (!last.arrayIndex) {
    delete (current as Record<string, unknown>)[last.key];
  }
}

function cloneValue<T>(value: T): T {
  if (value instanceof Uint8Array) return new Uint8Array(value) as T;
  if (value instanceof Date) return new Date(value.getTime()) as T;
  if (Array.isArray(value)) return value.map((item) => cloneValue(item)) as T;
  if (typeof value === "object" && value !== null) {
    const copy: Record<string, unknown> = {};
    for (const [key, item] of Object.entries(value)) {
      copy[key] = cloneValue(item);
    }
    return copy as T;
  }
  return value;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
  return typeof value === "object" && value !== null && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined;
}

function setValueAtPath(
  target: Record<string, unknown>,
  segments: readonly PathSegment[],
  value: unknown,
): void {
  let current: Record<string, unknown> | unknown[] = target;
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]!;
    const last = index === segments.length - 1;
    if (segment.arrayIndex) {
      if (!Array.isArray(current)) {
        throw new Error(`Path segment [${segment.key}] expects an array.`);
      }
      const position = Number(segment.key);
      if (last) {
        current[position] = value;
        return;
      }
      let next = current[position];
      if (typeof next !== "object" || next === null) {
        next = segments[index + 1]?.arrayIndex ? [] : {};
        current[position] = next;
      }
      current = next as Record<string, unknown> | unknown[];
      continue;
    }
    if (Array.isArray(current)) {
      throw new Error(`Path segment ${segment.key} expects an object.`);
    }
    if (last) {
      current[segment.key] = value;
      return;
    }
    let next = current[segment.key];
    if (typeof next !== "object" || next === null) {
      next = segments[index + 1]?.arrayIndex ? [] : {};
      current[segment.key] = next;
    }
    current = next as Record<string, unknown> | unknown[];
  }
}

/** Turns partial moment assignments into the complete public moment shape. */
function normalizeMoment(
  value: Record<string, unknown>,
  forcePoint?: "start" | "end",
): void {
  const point =
    forcePoint ??
    (value["point"] === "named" ? "named" : (value["point"] ?? "start"));
  value["type"] = "motion-moment";
  value["scope"] =
    typeof value["scope"] === "string" && value["scope"] !== ""
      ? value["scope"]
      : "certifier-scope";
  value["point"] = point;
  if (point === "named") {
    if (typeof value["name"] !== "string" || value["name"] === "") {
      value["name"] = "certifier-cue";
    }
  } else {
    delete value["name"];
  }
}

function normalizeTransition(props: Record<string, unknown>): void {
  const transition = asRecord(props["transition"]);
  if (transition === undefined) return;
  const kind = transition["kind"];
  if (kind === "fade") {
    props["transition"] = transitions.fade({
      duration:
        typeof transition["duration"] === "number"
          ? transition["duration"]
          : 500,
    });
  } else if (kind === "strips") {
    const dir = transition["direction"];
    props["transition"] = {
      type: "transition",
      kind: "strips",
      direction: typeof dir === "string" ? dir : "leftUp",
      duration:
        typeof transition["duration"] === "number"
          ? transition["duration"]
          : 500,
    };
  } else if (kind === "push") {
    const from = transition["from"];
    props["transition"] = {
      type: "transition",
      kind: "push",
      from: typeof from === "string" ? from : "left",
      duration:
        typeof transition["duration"] === "number"
          ? transition["duration"]
          : 500,
    };
  } else if (kind === "flip") {
    const dir = transition["direction"];
    props["transition"] = {
      type: "transition",
      kind: "flip",
      direction: typeof dir === "string" ? dir : "left",
      fallback: transitions.fade(),
      duration:
        typeof transition["duration"] === "number"
          ? transition["duration"]
          : 500,
    };
  } else if (kind === "morph") {
    const by = transition["by"];
    props["transition"] = {
      type: "transition",
      kind: "morph",
      by: typeof by === "string" ? by : "object",
      fallback: transitions.fade(),
      duration:
        typeof transition["duration"] === "number"
          ? transition["duration"]
          : 500,
    };
  }
}

/**
 * Completes sibling required fields on partial sub-object assignments (motion moments, theme
 * fills, transitions, position offsets) without ever dropping an assigned path.
 */
function normalizeDerivedProps(
  props: Record<string, unknown>,
  assignments: ReadonlyMap<string, unknown>,
): void {
  for (const key of ["startAt", "publishStart", "publishEnd"]) {
    const value = asRecord(props[key]);
    if (value === undefined) continue;
    if (value["type"] === "motion-offset") {
      const moment = asRecord(value["moment"]) ?? {};
      normalizeMoment(moment, "start");
      value["moment"] = moment;
      if (
        typeof value["offsetMs"] !== "number" ||
        !Number.isInteger(value["offsetMs"]) ||
        (value["offsetMs"] as number) < 0
      ) {
        value["offsetMs"] = 0;
      }
    } else if (key === "startAt") {
      normalizeMoment(value);
    } else {
      value["type"] = "motion-moment";
      value["scope"] =
        typeof value["scope"] === "string" && value["scope"] !== ""
          ? value["scope"]
          : "certifier-scope";
      if (value["point"] !== "start" && value["point"] !== "end") {
        value["point"] = "named";
        value["name"] = "certifier-cue";
      } else {
        delete value["name"];
      }
    }
  }

  for (const owner of [props, asRecord(props["style"])]) {
    if (owner === undefined) continue;
    if (owner["position"] !== undefined && owner["position"] !== "absolute") {
      for (const offset of ["left", "top", "right", "bottom"]) {
        delete owner[offset];
      }
    }
  }

  if (assignments.has("transition.kind")) {
    normalizeTransition(props);
  }

  const ownerMotion = asRecord(props["motion"]);
  if (ownerMotion !== undefined && Array.isArray(ownerMotion["steps"])) {
    for (const rawStep of ownerMotion["steps"]) {
      const stepItem = asRecord(rawStep);
      if (stepItem === undefined) continue;
      if (stepItem["trigger"] === undefined) stepItem["trigger"] = "click";
      if (
        !Array.isArray(stepItem["effects"]) ||
        stepItem["effects"].length === 0
      ) {
        stepItem["effects"] = [
          { target: { spid: 2 }, effect: fade({ duration: 200 }) },
        ];
      }
    }
  }

  for (const container of ["theme", "themeOverride"]) {
    const theme = asRecord(props[container]);
    const formatScheme = asRecord(theme?.["formatScheme"]);
    if (formatScheme === undefined) continue;
    const normalizeFill = (rawFill: unknown): unknown => {
      const fill = asRecord(rawFill);
      if (fill === undefined) return rawFill;
      if (fill["kind"] === "none") {
        return { kind: "none" };
      }
      if (fill["kind"] === "solid") {
        return {
          kind: "solid",
          color: asRecord(fill["color"]) ?? { color: "#2563EB" },
        };
      }
      if (fill["kind"] === "gradient" || fill["stops"] !== undefined) {
        return {
          kind: "gradient",
          ...(fill["rotWithShape"] === undefined
            ? {}
            : { rotWithShape: fill["rotWithShape"] }),
          stops: [
            { position: 0, color: { color: "#2563EB" } },
            { position: 1, color: { color: "#059669" } },
          ],
          ...(asRecord(fill["linear"]) === undefined &&
          asRecord(fill["path"]) === undefined
            ? { linear: { angle: 45 } }
            : {}),
          ...(fill["linear"] === undefined ? {} : { linear: fill["linear"] }),
          ...(fill["path"] === undefined ? {} : { path: fill["path"] }),
        };
      }
      return rawFill;
    };
    for (const part of ["fillStyles", "bgFillStyles"] as const) {
      const fills = formatScheme[part];
      if (!Array.isArray(fills)) continue;
      for (let index = 0; index < fills.length; index += 1) {
        fills[index] = normalizeFill(fills[index]);
      }
    }
    const lineStyles = formatScheme["lineStyles"];
    if (Array.isArray(lineStyles)) {
      for (const rawLine of lineStyles) {
        const lineStyle = asRecord(rawLine);
        if (lineStyle === undefined || lineStyle["fill"] === undefined)
          continue;
        lineStyle["fill"] = normalizeFill(lineStyle["fill"]);
      }
    }
  }

  const styleRecord = asRecord(props["style"]);
  if (styleRecord !== undefined) {
    for (const side of [
      "borderTop",
      "borderRight",
      "borderBottom",
      "borderLeft",
    ] as const) {
      const sideBorder = asRecord(styleRecord[side]);
      if (sideBorder === undefined) continue;
      if (sideBorder["color"] === undefined) sideBorder["color"] = "#1D4ED8";
      if (sideBorder["width"] === undefined) sideBorder["width"] = 2;
    }
  }

  const placeholders = asRecord(props["placeholders"]);
  const slotRecord = asRecord(placeholders?.["slot"]);
  const listStyles = asRecord(slotRecord?.["listStyles"]);
  const levelOne = asRecord(listStyles?.["1"]);
  const levelStroke = asRecord(levelOne?.["textStroke"]);
  if (levelStroke !== undefined) {
    if (levelStroke["color"] === undefined) levelStroke["color"] = "#1D4ED8";
    if (levelStroke["width"] === undefined) levelStroke["width"] = 2;
  }
}

/**
 * Sentinel assignment value that removes the assigned path instead of writing a value, letting
 * omission baselines rebuild the authored node tree without the declared property.
 */
const omitProperty = Symbol("omit-property");

export function applyAssignments(
  base: Readonly<Record<string, unknown>>,
  assignments: ReadonlyMap<string, unknown>,
): Record<string, unknown> {
  const props = cloneValue(base) as Record<string, unknown>;
  for (const [path, value] of assignments) {
    if (value === omitProperty) {
      deleteValueAtPath(props, path);
      continue;
    }
    setValueAtPath(props, parsePath(path), cloneValue(value));
  }
  normalizeDerivedProps(props, assignments);
  return props;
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

const baseStroke = { color: "#0F172A", width: 1 } as const;
const baseShadow = {
  color: "#0F172A",
  blur: 2,
  angle: 45,
  distance: 2,
} as const;

const canvasStyle = {
  position: "absolute" as const,
  left: 40,
  top: 40,
  width: 280,
  height: 160,
};

const baseTextDecorations = {
  textStroke: { ...baseStroke },
  textShadow: { ...baseShadow },
} as const;

const canvasTextStyle = {
  ...canvasStyle,
  ...baseTextDecorations,
};

const tableBorders = {
  border: { ...baseStroke },
} as const;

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

const baseThemeOverride = {
  formatScheme: {
    fillStyles: [
      {
        kind: "gradient" as const,
        stops: [
          { position: 0, color: { color: "#2563EB" } },
          { position: 1, color: { color: "#059669" } },
        ],
        linear: { angle: 45 },
      },
    ],
    lineStyles: [
      {
        widthEmu: 12_700,
        fill: { kind: "solid" as const, color: { color: "#1E293B" } },
      },
    ],
    bgFillStyles: [
      {
        kind: "gradient" as const,
        stops: [
          { position: 0, color: { color: "#F8FAFC" } },
          { position: 1, color: { color: "#E2E8F0" } },
        ],
        linear: { angle: 45 },
      },
    ],
  },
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

const publicSurface = extractPublicTypes();

function createNodeSpec(options: {
  readonly id: string;
  readonly declaration: string;
  readonly capability: OfficialCapabilityName;
  readonly rootPath?: string;
  readonly rootPaths?: readonly string[];
  readonly layoutContext?: LayoutContext;
  readonly variantDiscriminator?: VariantDiscriminator;
  readonly variantDiscriminators?: readonly VariantDiscriminator[];
  readonly presencePaths?: readonly string[];
  readonly extraSlots?: readonly CoverageSlot[];
  readonly baseProps: Readonly<Record<string, unknown>>;
  readonly transformProps?: (
    props: Record<string, unknown>,
    assignments: ReadonlyMap<string, unknown>,
  ) => void;
  readonly create: (
    props: Record<string, unknown>,
    index: number,
  ) => CommonNode;
  readonly wrap: (target: CommonNode, index: number) => readonly CommonNode[];
}): GenerationSpec {
  const target: CoverageTarget = {
    specId: options.id,
    declaration: options.declaration,
    ...(options.rootPath === undefined ? {} : { rootPath: options.rootPath }),
    ...(options.rootPaths === undefined
      ? {}
      : { rootPaths: options.rootPaths }),
    ...(options.layoutContext === undefined
      ? {}
      : { layoutContext: options.layoutContext }),
    ...(options.variantDiscriminator === undefined
      ? {}
      : { variantDiscriminator: options.variantDiscriminator }),
    ...(options.variantDiscriminators === undefined
      ? {}
      : { variantDiscriminators: options.variantDiscriminators }),
    ...(options.presencePaths === undefined
      ? {}
      : { presencePaths: options.presencePaths }),
    ...(options.extraSlots === undefined
      ? {}
      : { extraSlots: options.extraSlots }),
  };
  const slots = deriveCoverageSlots(publicSurface, target);
  const targetIdFor = (index: number): string | undefined =>
    "id" in options.baseProps ? uniqueId(options.id, index) : undefined;
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const props = applyAssignments(options.baseProps, assignments);
    options.transformProps?.(props, assignments);
    const targetId = targetIdFor(index);
    if (targetId !== undefined) props["id"] = targetId;
    return props;
  };
  return {
    id: options.id,
    declaration: options.declaration,
    capability: options.capability,
    target,
    slots,
    singleton: false,
    targetIdFor,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      const targetNode = options.create(props, index);
      const targetId = targetIdFor(index);
      return {
        props,
        ...(targetId === undefined ? {} : { targetId }),
        masters: [],
        slides: options.wrap(targetNode, index),
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary(options.declaration, props),
      };
    },
  };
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
    style: { width: 80, height: 24 },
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

function generatedLayout(id: string): ReturnType<typeof defineSlideLayout> {
  return defineSlideLayout({
    id,
    name: `Generated Layout ${id}`,
    type: "obj",
    preserve: true,
  });
}

// ---------------------------------------------------------------------------
// Declaration specs (zero slotPaths whitelists)
// ---------------------------------------------------------------------------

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
        flexWrap: "nowrap",
        alignItems: "center",
        position: "absolute",
        left: 32,
        top: 32,
        width: 480,
        height: 180,
        gap: 8,
        background: "#EFF6FF",
      },
    }).append(
      target,
      shape({
        id: `${specId}-sibling-${index}`,
        style: { width: 120, height: 40, background: "#059669" },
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
        alignItems: "center",
        justifyItems: "center",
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
    border: { ...baseStroke },
    textStroke: { ...baseStroke },
    textShadow: { ...baseShadow },
    boxShadow: { ...baseShadow },
  },
};

const shapeSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "shape",
    declaration: "shape",
    capability: "shape",
    layoutContext: "canvas",
    baseProps: shapeBase,
    create: (props) => shape(props as never),
    wrap: (target, index) => canvas(target, index, "shape"),
  }),
  createNodeSpec({
    id: "shape-flex-child",
    declaration: "shape",
    capability: "box",
    rootPaths: ["style.alignSelf", "style.position"],
    layoutContext: "flex-item",
    extraSlots: [
      { path: "style.flexGrow", values: [0, 1] },
      { path: "style.flexShrink", values: [0, 2] },
      { path: "style.flexBasis", values: ["auto", 80] },
      { path: "style.opacity", values: [0.5, 0.9] },
    ],
    baseProps: {
      id: "shape",
      style: {
        width: 160,
        height: 80,
        background: "#2563EB",
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
      },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) => flexHost(target, index, "shape-flex-child"),
  }),
  createNodeSpec({
    id: "shape-grid-child",
    declaration: "shape",
    capability: "box",
    rootPaths: ["style.alignSelf", "style.justifySelf", "style.position"],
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
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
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
    layoutContext: "block",
    baseProps: {
      id: "box",
      style: {
        display: "block",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
      },
    },
    create: (props, index) =>
      box(props as never).append(
        probeText(index, "box-block"),
        shape({
          id: `block-child-${index}`,
          style: { width: 80, height: 40, background: "#2563EB" },
        }),
      ),
    wrap: (target, index) => canvas(target, index, "box-block"),
  }),
  createNodeSpec({
    id: "box-flex",
    declaration: "box",
    capability: "box",
    layoutContext: "flex-container",
    baseProps: {
      id: "box",
      style: {
        display: "flex",
        flexDirection: "row",
        flexWrap: "wrap",
        position: "absolute",
        left: 40,
        top: 40,
        width: 360,
        height: 180,
        background: "#EFF6FF",
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
      },
    },
    // Multiple children narrower than the container and wrapping across two lines ensure every
    // flex alignment (`justifyContent`, `alignItems`, `alignContent`) visibly shifts layout; an
    // auto-height child ensures `alignItems: "stretch"` differs from `"flex-start"` / `"start"`.
    create: (props, index) =>
      box(props as never).append(
        probeText(index, "box-flex"),
        shape({
          id: `flex-child-a-${index}`,
          style: { width: 100, minHeight: 20, background: "#2563EB" },
        }),
        shape({
          id: `flex-child-b-${index}`,
          style: { width: 100, height: 48, background: "#059669" },
        }),
        shape({
          id: `flex-child-c-${index}`,
          style: { width: 200, height: 32, background: "#D97706" },
        }),
      ),
    wrap: (target, index) => canvas(target, index, "box-flex"),
  }),
  createNodeSpec({
    id: "box-grid",
    declaration: "box",
    capability: "box",
    layoutContext: "grid-container",
    extraSlots: [
      { path: "style.gridAutoRows", values: ["80px", "1fr"] },
      { path: "style.rowGap", values: [0, 12] },
      { path: "style.columnGap", values: [0, 12] },
    ],
    baseProps: {
      id: "box",
      style: {
        display: "grid",
        gridTemplateColumns: "120px 120px",
        gridTemplateRows: "70px 70px",
        position: "absolute",
        left: 40,
        top: 40,
        width: 320,
        height: 360,
        background: "#EFF6FF",
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
      },
    },
    // Auto-sized first child makes `alignItems` / `justifyItems` distinguish `"stretch"` from
    // `"flex-start"` / `"start"`, while 7 flow children populate two implicit auto rows.
    create: (props, index) =>
      box(props as never).append(
        probeText(index, "box-grid"),
        shape({
          id: `grid-child-a-${index}`,
          style: { minWidth: 40, minHeight: 20, background: "#2563EB" },
        }),
        shape({
          id: `grid-child-b-${index}`,
          style: { width: 80, height: 40, background: "#059669" },
        }),
        shape({
          id: `grid-child-c-${index}`,
          style: { width: 80, height: 40, background: "#D97706" },
        }),
        shape({
          id: `grid-child-d-${index}`,
          style: { width: 80, height: 40, background: "#7C3AED" },
        }),
        shape({
          id: `grid-child-e-${index}`,
          style: { width: 80, height: 60, background: "#DC2626" },
        }),
        shape({
          id: `grid-child-f-${index}`,
          style: { width: 80, height: 40, background: "#0891B2" },
        }),
        shape({
          id: `grid-child-g-${index}`,
          style: { width: 80, height: 20, background: "#4F46E5" },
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
  style: { boxShadow: { ...baseShadow } },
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

/** Narrow flip spec used by the certifier counterexample test. */
export function buildShapeFlipCounterexampleSpec(): GenerationSpec {
  return createNodeSpec({
    id: "shape-flip",
    declaration: "shape",
    capability: "shape",
    rootPaths: ["style.flipH", "style.flipV"],
    layoutContext: "canvas",
    baseProps: {
      id: "shape",
      style: { ...canvasStyle, background: "#2563EB" },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) => canvas(target, index, "shape-flip"),
  });
}

/** Narrow line-port spec used by the certifier counterexample test. */
export function buildLinePortCounterexampleSpec(): GenerationSpec {
  return createNodeSpec({
    id: "line-ports",
    declaration: "line",
    capability: "line",
    rootPaths: ["from", "to"],
    baseProps: lineBaseProps,
    create: (props) => line(props),
    wrap: (target, index) => lineCaseSlide(target, index, "line-ports"),
  });
}

const mediaSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "line",
    declaration: "line",
    layoutContext: "canvas",
    capability: "line",
    extraSlots: [{ path: "stroke.width", values: [1, 3] }],
    baseProps: lineBaseProps,
    create: (props) => line(props),
    wrap: (target, index) => lineCaseSlide(target, index, "line"),
  }),
  createNodeSpec({
    id: "image",
    declaration: "image",
    layoutContext: "canvas",
    capability: "image",
    extraSlots: [{ path: "alt", values: ["Probe image", "图片替代文本"] }],
    baseProps: {
      id: "image",
      src: pngFixture,
      fit: "contain",
      style: {
        ...canvasStyle,
        width: 240,
        height: 160,
        border: { ...baseStroke },
        boxShadow: { ...baseShadow },
      },
    },
    create: (props) => image(props as never),
    wrap: (target, index) => canvas(target, index, "image"),
  }),
  createNodeSpec({
    id: "video",
    declaration: "video",
    layoutContext: "canvas",
    capability: "video",
    baseProps: {
      id: "video",
      src: mp4Fixture,
      style: {
        ...canvasStyle,
        width: 240,
        height: 140,
        border: { ...baseStroke },
        boxShadow: { ...baseShadow },
      },
    },
    create: (props) => video(props as never),
    wrap: (target, index) => canvas(target, index, "video"),
  }),
  createNodeSpec({
    id: "audio",
    declaration: "audio",
    layoutContext: "canvas",
    capability: "audio",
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
    layoutContext: "canvas",
    baseProps: {
      id: "table",
      columns: [180, 180],
      style: {
        position: "absolute",
        left: 40,
        top: 40,
        width: 360,
        ...tableBorders,
        ...baseTextDecorations,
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
    baseProps: {
      id: "row",
      style: {
        height: 48,
        ...tableBorders,
        ...baseTextDecorations,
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
    baseProps: {
      id: "cell",
      style: {
        ...tableBorders,
        ...baseTextDecorations,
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

const chartStyle = {
  ...canvasStyle,
  width: 360,
  height: 220,
  ...baseTextDecorations,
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

type ChartGroupKind = keyof typeof chartGroups;

const allChartKinds: readonly ChartGroupKind[] = [
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "pieOfPie",
  "barOfPie",
  "scatter",
  "bubble",
  "radar",
  "stock",
];

const chartSpecs: readonly GenerationSpec[] = [
  // Unified full-declaration chart spec on a `line` group, which supports dataTable, displayBlanksAs
  // ("gap" | "span" | "zero"), legend, title, plotArea, colorMapOverride, and themeOverride cleanly.
  createNodeSpec({
    id: "chart",
    declaration: "chart",
    capability: "chart",
    layoutContext: "canvas",
    baseProps: {
      id: "chart",
      legend: {
        position: "right",
        border: { color: "#0F172A", width: 1 },
        style: { ...baseTextDecorations },
        entries: { "0": { hidden: false } },
      },
      plotArea: {
        border: { color: "#0F172A", width: 1 },
      },
      title: {
        text: "Generated chart",
        border: { color: "#0F172A", width: 1 },
        style: { ...baseTextDecorations },
      },
      dataTable: {
        showHorzBorder: true,
        showVertBorder: true,
        showOutline: true,
        showKeys: true,
        line: { color: "#0F172A", width: 1 },
        style: { ...baseTextDecorations },
      },
      style: chartStyle,
      colorMapOverride: { ...colorMap },
      themeOverride: cloneValue(baseThemeOverride),
      groups: [cloneValue(chartGroups.line)],
    },
    create: (props) => chart(props as never),
    wrap: (target, index) => canvas(target, index, "chart"),
  }),
  createNodeSpec({
    id: "chart-data-table-toggle",
    declaration: "chart",
    capability: "chart",
    rootPaths: ["displayBlanksAs"],
    layoutContext: "canvas",
    extraSlots: [
      { path: "dataTable", values: [false, true] },
      { path: "groups[0].kind", values: allChartKinds },
    ],
    baseProps: {
      id: "chart",
      legend: {
        position: "right",
        border: { color: "#0F172A", width: 1 },
        style: { ...baseTextDecorations },
        entries: { "0": { hidden: false } },
      },
      style: chartStyle,
      groups: [cloneValue(chartGroups.column)],
    },
    transformProps(props, assignments) {
      const kind = assignments.get("groups[0].kind");
      if (typeof kind === "string" && kind in chartGroups) {
        props["groups"] = [cloneValue(chartGroups[kind as ChartGroupKind])];
      }
    },
    create: (props) => chart(props as never),
    wrap: (target, index) => canvas(target, index, "chart-data-table-toggle"),
  }),
  createNodeSpec({
    id: "chart-details",
    declaration: "chart",
    capability: "chart",
    rootPath: "displayBlanksAs",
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
    layoutContext: "canvas",
    capability: "text",
    baseProps: {
      id: "text",
      style: {
        ...canvasTextStyle,
        border: { ...baseStroke },
        boxShadow: { ...baseShadow },
      },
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
    layoutContext: "canvas",
    capability: "text",
    baseProps: {
      id: "paragraph",
      style: { ...baseTextDecorations },
    },
    create: (props, index) =>
      text(undefined, {
        id: `paragraph-text-${index}`,
        style: { ...canvasStyle },
      }).append(
        paragraph(props as never).append(
          span("Generated probe", { id: `paragraph-span-${index}` }),
        ),
      ),
    wrap: (target, index) => canvas(target, index, "paragraph"),
  }),
  ...(
    [
      ["span", "span"],
      ["sup", "sup"],
      ["sub", "sub"],
      ["slide-number", "slideNumber"],
      ["date-time", "dateTime"],
    ] as const
  ).map(([id, factory]) =>
    createNodeSpec({
      id,
      declaration: id,
      capability: "text",
      baseProps: {
        id,
        style: { ...baseTextDecorations },
      },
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
    layoutContext: "canvas",
    capability: "notes",
    baseProps: {
      id: "notes",
      style: { ...baseTextDecorations },
    },
    create: (props) => notes("Generated speaker notes", props as never),
    wrap: (target, index) => canvas(target, index, "notes"),
  }),
];

const annotationSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "comment",
    declaration: "comment",
    layoutContext: "canvas",
    capability: "comment",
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
    layoutContext: "canvas",
    capability: "group",
    baseProps: {
      id: "group",
      style: { ...canvasTextStyle },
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

type FooterSlot = "footer" | "dateTime" | "slideNumber";

function footerSlotValue(
  slot: FooterSlot,
  withDecorations = true,
): Record<string, unknown> {
  const style = {
    position: "absolute" as const,
    left: 40,
    top: 40,
    width: 320,
    height: 30,
    ...(withDecorations ? baseTextDecorations : {}),
  };
  if (slot === "dateTime") {
    return { visible: true, format: "datetime1", style };
  }
  if (slot === "footer") {
    return { visible: true, text: "Generated footer", style };
  }
  return { visible: true, style };
}

const pageSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "slide",
    declaration: "slide",
    capability: "masters",
    layoutContext: "canvas",
    baseProps: {
      id: "slide",
      background: "#F8FAFC",
      transition: transitions.fade({ duration: 500 }),
      colorMapOverride: { ...colorMap },
      dateTime: footerSlotValue("dateTime", true),
      footer: footerSlotValue("footer", true),
      slideNumber: footerSlotValue("slideNumber", true),
      style: { ...baseTextDecorations },
      themeOverride: cloneValue(baseThemeOverride),
    },
    create: (props, index) =>
      slide(props as never).append(
        text(undefined, {
          id: `slide-probe-text-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 90,
            width: 320,
            height: 48,
          },
        }).append(
          paragraph(undefined, { id: `slide-probe-p-${index}` }).append(
            span("Slide style probe", { id: `slide-probe-span-${index}` }),
          ),
        ),
      ),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-fade",
    declaration: "slide",
    capability: "transition",
    rootPath: "transition",
    variantDiscriminator: { path: "transition", value: "fade" },
    extraSlots: [{ path: "transition.duration", values: [250, 750] }],
    baseProps: { id: "slide", transition: transitions.fade({ duration: 500 }) },
    create: (props, index) =>
      slide(props as never).append(
        text(undefined, {
          id: `slide-probe-text-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 90,
            width: 320,
            height: 48,
          },
        }).append(
          paragraph(undefined, { id: `slide-probe-p-${index}` }).append(
            span("Slide style probe", { id: `slide-probe-span-${index}` }),
          ),
        ),
      ),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-strips",
    declaration: "slide",
    capability: "transition",
    rootPath: "transition",
    variantDiscriminator: { path: "transition", value: "strips" },
    extraSlots: [{ path: "transition.duration", values: [250, 750] }],
    baseProps: {
      id: "slide",
      transition: transitions.strips({ direction: "leftUp", duration: 500 }),
    },
    create: (props, index) =>
      slide(props as never).append(
        text(undefined, {
          id: `slide-probe-text-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 90,
            width: 320,
            height: 48,
          },
        }).append(
          paragraph(undefined, { id: `slide-probe-p-${index}` }).append(
            span("Slide style probe", { id: `slide-probe-span-${index}` }),
          ),
        ),
      ),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-push",
    declaration: "slide",
    capability: "transition",
    rootPath: "transition",
    variantDiscriminator: { path: "transition", value: "push" },
    extraSlots: [{ path: "transition.duration", values: [250, 750] }],
    baseProps: {
      id: "slide",
      transition: transitions.push({ from: "left", duration: 500 }),
    },
    create: (props, index) =>
      slide(props as never).append(
        text(undefined, {
          id: `slide-probe-text-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 90,
            width: 320,
            height: 48,
          },
        }).append(
          paragraph(undefined, { id: `slide-probe-p-${index}` }).append(
            span("Slide style probe", { id: `slide-probe-span-${index}` }),
          ),
        ),
      ),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-flip",
    declaration: "slide",
    capability: "transition",
    rootPath: "transition",
    variantDiscriminator: { path: "transition", value: "flip" },
    extraSlots: [{ path: "transition.duration", values: [250, 750] }],
    baseProps: {
      id: "slide",
      transition: transitions.flip({
        direction: "left",
        fallback: transitions.fade(),
      }),
    },
    create: (props, index) =>
      slide(props as never).append(
        text(undefined, {
          id: `slide-probe-text-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 90,
            width: 320,
            height: 48,
          },
        }).append(
          paragraph(undefined, { id: `slide-probe-p-${index}` }).append(
            span("Slide style probe", { id: `slide-probe-span-${index}` }),
          ),
        ),
      ),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-morph",
    declaration: "slide",
    capability: "transition",
    rootPath: "transition",
    variantDiscriminator: { path: "transition", value: "morph" },
    extraSlots: [{ path: "transition.duration", values: [250, 750] }],
    baseProps: {
      id: "slide",
      transition: transitions.morph({
        by: "object",
        fallback: transitions.fade(),
      }),
    },
    create: (props, index) =>
      slide(props as never).append(
        text(undefined, {
          id: `slide-probe-text-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 90,
            width: 320,
            height: 48,
          },
        }).append(
          paragraph(undefined, { id: `slide-probe-p-${index}` }).append(
            span("Slide style probe", { id: `slide-probe-span-${index}` }),
          ),
        ),
      ),
    wrap: (target) => [target],
  }),
];

const masterStyle = {
  ...baseTextDecorations,
};

function masterSpecsList(): readonly GenerationSpec[] {
  // Top-level SlideMaster spec (placeholders, footerPlaceholders, motion, theme are partitioned
  // into dedicated top-level subtree specs so placeholders.slot.geometry(187) does not multiply
  // with unrelated textStyles/colorMap slots; assertSurfaceCompleteness verifies 100% union!).
  const masterTarget: CoverageTarget = {
    specId: "slide-master",
    declaration: "slide-master",
    rootPaths: [
      "background",
      "colorMap",
      "headerFooter",
      "preserve",
      "style",
      "textStyles",
      "transition",
    ],
    layoutContext: "canvas",
  };
  const masterSlots = deriveCoverageSlots(publicSurface, masterTarget);
  const masterTargetId = (index: number): string => `master-${index}`;
  const masterPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        id: masterTargetId(index),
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
        textStyles: {
          titleStyle: { 1: { align: "left" } },
          bodyStyle: { 1: { align: "left" } },
          otherStyle: { 1: { align: "left" } },
        },
        background: "#F8FAFC",
        transition: transitions.fade({ duration: 500 }),
      },
      assignments,
    );
  const slideMasterSpec: GenerationSpec = {
    id: "slide-master",
    declaration: "slide-master",
    capability: "masters",
    target: masterTarget,
    slots: masterSlots,
    singleton: false,
    targetIdFor: masterTargetId,
    propsFor: masterPropsFor,
    build(assignments, index) {
      const props = masterPropsFor(assignments, index);
      const definition = generatedLayout(`generated-layout-master-${index}`);
      const sharedText = text(undefined, {
        id: `text-master-${index}`,
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 320,
          height: 60,
        },
      }).append(
        paragraph(undefined, { id: `p-master-${index}` }).append(
          span("Inherited style probe", { id: `span-master-${index}` }),
        ),
      );
      const master = slideMaster(props as never).append(
        sharedText,
        slideLayout(definition),
      );
      return {
        props,
        targetId: masterTargetId(index),
        masters: [master],
        slides: [slide({ id: `slide-master-${index}`, layout: definition })],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("slide-master", props),
      };
    },
  };

  // Dedicated SlideMaster placeholder spec covering all 6 PowerPoint-verified MasterPlaceholderRole
  // values (`title`, `body`, `dt`, `sldNum`, `ftr`, `hdr`) plus geometry/orient/size/style.
  const masterPhTarget: CoverageTarget = {
    specId: "master-placeholders",
    declaration: "slide-master",
    rootPath: "placeholders.slot",
    layoutContext: "canvas",
  };
  const masterPhSlots = deriveCoverageSlots(publicSurface, masterPhTarget);
  const masterPhTargetId = (index: number): string => `master-ph-${index}`;
  const masterPhPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        id: masterPhTargetId(index),
        name: `Generated Master PH ${index}`,
        preserve: true,
        placeholders: {
          slot: {
            type: "title",
            geometry: "rect",
            style: {
              position: "absolute",
              left: 40,
              top: 40,
              width: 360,
              height: 80,
              background: "#EFF6FF",
              border: { ...baseStroke },
              ...baseTextDecorations,
            },
          },
        },
      },
      assignments,
    );
  const masterPlaceholdersSpec: GenerationSpec = {
    id: "master-placeholders",
    declaration: "slide-master",
    capability: "placeholder",
    target: masterPhTarget,
    slots: masterPhSlots,
    singleton: false,
    targetIdFor: masterPhTargetId,
    propsFor: masterPhPropsFor,
    build(assignments, index) {
      const props = masterPhPropsFor(assignments, index);
      const definition = generatedLayout(`master-ph-layout-${index}`);
      const master = slideMaster(props as never).append(
        slideLayout(definition),
      );
      return {
        props,
        targetId: masterPhTargetId(index),
        masters: [master],
        slides: [slide({ id: `master-ph-slide-${index}`, layout: definition })],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("slide-master", props),
      };
    },
  };

  // Top-level SlideLayout spec (batches layouts under one shared master in composeBatchDeck!).
  const layoutTarget: CoverageTarget = {
    specId: "slide-layout",
    declaration: "slide-layout",
    rootPaths: [
      "background",
      "colorMapOverride",
      "headerFooter",
      "motion",
      "preserve",
      "showMasterPlaceholderAnimations",
      "showMasterShapes",
      "style",
      "themeOverride",
      "transition",
      "type",
      "userDrawn",
    ],
    layoutContext: "canvas",
  };
  const layoutSlots = deriveCoverageSlots(publicSurface, layoutTarget);
  const layoutTargetId = (index: number): string => `slide-layout-${index}`;
  const layoutPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        id: layoutTargetId(index),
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
        background: "#F8FAFC",
        themeOverride: cloneValue(baseThemeOverride),
        transition: transitions.fade({ duration: 500 }),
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
  const slideLayoutSpec: GenerationSpec = {
    id: "slide-layout",
    declaration: "slide-layout",
    capability: "masters",
    target: layoutTarget,
    slots: layoutSlots,
    singleton: false,
    targetIdFor: layoutTargetId,
    propsFor: layoutPropsFor,
    build(assignments, index) {
      const props = layoutPropsFor(assignments, index);
      const definition = defineSlideLayout(props as never);
      const sharedText = text(undefined, {
        id: `text-layout-${index}`,
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 320,
          height: 60,
        },
      }).append(
        paragraph(undefined, { id: `p-layout-${index}` }).append(
          span("Inherited style probe", { id: `span-layout-${index}` }),
        ),
      );
      const layoutNode = slideLayout(definition).append(sharedText);
      return {
        props,
        targetId: layoutTargetId(index),
        masters: [],
        sharedMasterLayouts: [layoutNode],
        slides: [
          slide({ id: `slide-layout-page-${index}`, layout: definition }),
        ],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("slide-layout", props),
      };
    },
  };

  // Dedicated SlideLayout placeholder spec (batched under 1 shared master for ~3.7s/500 layouts!).
  const layoutPhTarget: CoverageTarget = {
    specId: "layout-placeholders",
    declaration: "slide-layout",
    rootPath: "placeholders.slot",
    layoutContext: "canvas",
  };
  const layoutPhSlots = deriveCoverageSlots(publicSurface, layoutPhTarget);
  const layoutPhTargetId = (index: number): string => `layout-ph-${index}`;
  const layoutPhPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        id: layoutPhTargetId(index),
        name: `Generated Layout PH ${index}`,
        type: "obj",
        preserve: true,
        placeholders: {
          slot: {
            type: "obj",
            idx: 1,
            geometry: "rect",
            style: {
              position: "absolute",
              left: 40,
              top: 40,
              width: 360,
              height: 120,
              background: "#EFF6FF",
              border: { ...baseStroke },
              ...baseTextDecorations,
            },
          },
        },
      },
      assignments,
    );
  const layoutPlaceholdersSpec: GenerationSpec = {
    id: "layout-placeholders",
    declaration: "slide-layout",
    capability: "placeholder",
    target: layoutPhTarget,
    slots: layoutPhSlots,
    singleton: false,
    targetIdFor: layoutPhTargetId,
    propsFor: layoutPhPropsFor,
    build(assignments, index) {
      const props = layoutPhPropsFor(assignments, index);
      const definition = defineSlideLayout(props as never);
      return {
        props,
        targetId: layoutPhTargetId(index),
        masters: [],
        sharedMasterLayouts: [slideLayout(definition)],
        slides: [slide({ id: `layout-ph-slide-${index}`, layout: definition })],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("slide-layout", props),
      };
    },
  };

  return [
    slideMasterSpec,
    masterPlaceholdersSpec,
    slideLayoutSpec,
    layoutPlaceholdersSpec,
  ];
}

const masterSpecs = masterSpecsList();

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
    rootPath: fillPath,
    variantDiscriminator: { path: fillPath, value: "gradient" },
    presencePaths: [`${fillPath}.linear`, `${fillPath}.path`],
  };
  const slots = deriveCoverageSlots(publicSurface, target);
  const targetIdFor = (index: number): string =>
    options.declaration === "slide-master"
      ? `${options.id}-master-${index}`
      : `${options.id}-slide-${index}`;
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
            id: targetIdFor(index),
            name: `Generated Theme Master ${index}`,
            preserve: true,
            [container]: baseTheme(),
          }
        : { id: targetIdFor(index), [container]: baseTheme() };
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
  return {
    id: options.id,
    declaration: options.declaration,
    capability: "masters",
    target,
    slots,
    singleton: false,
    targetIdFor,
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
          targetId: targetIdFor(index),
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
        targetId: targetIdFor(index),
        masters: [],
        slides: [slide(props as never)],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary(options.declaration, props),
      };
    },
  };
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
    rootPath: path,
    layoutContext: "canvas",
  };
  const slots = deriveCoverageSlots(publicSurface, target);
  const targetIdFor = (index: number): string => `${options.id}-${index}`;
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> => {
    const base: Record<string, unknown> = isSlide
      ? {
          id: targetIdFor(index),
          [options.slot]: footerSlotValue(options.slot, true),
        }
      : options.declaration === "slide-layout"
        ? {
            id: targetIdFor(index),
            name: `Generated Footer Layout ${index}`,
            type: "obj",
            preserve: true,
            footerPlaceholders: {
              [options.slot]: footerSlotValue(options.slot, true),
            },
          }
        : {
            id: targetIdFor(index),
            name: `Generated Footer Master ${index}`,
            preserve: true,
            footerPlaceholders: {
              [options.slot]: footerSlotValue(options.slot, true),
            },
          };
    return applyAssignments(base, assignments);
  };
  return {
    id: options.id,
    declaration: options.declaration,
    capability: "footer-placeholder",
    target,
    slots,
    singleton: false,
    targetIdFor,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      if (options.declaration === "slide") {
        return {
          props,
          targetId: targetIdFor(index),
          masters: [],
          slides: [slide(props as never)],
          sections: [],
          deckProps: defaultDeckProps,
          summary: nodeSummary(options.declaration, props),
        };
      }
      if (options.declaration === "slide-layout") {
        const definition = defineSlideLayout(props as never);
        return {
          props,
          targetId: targetIdFor(index),
          masters: [],
          sharedMasterLayouts: [slideLayout(definition)],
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
      }
      const definition = generatedLayout(
        `footer-layout-${options.id}-${index}`,
      );
      const master = slideMaster(props as never).append(
        slideLayout(definition),
      );
      return {
        props,
        targetId: targetIdFor(index),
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
    id: "master-slide-number-placeholder",
    declaration: "slide-master",
    slot: "slideNumber",
  }),
  footerPlaceholderSpec({
    id: "layout-footer-placeholder",
    declaration: "slide-layout",
    slot: "footer",
  }),
  footerPlaceholderSpec({
    id: "layout-date-time-placeholder",
    declaration: "slide-layout",
    slot: "dateTime",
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

const ownerMotionSpec: GenerationSpec = (() => {
  const target: CoverageTarget = {
    specId: "master-owner-motion",
    declaration: "slide-master",
    rootPath: "motion",
  };
  const slots = deriveCoverageSlots(publicSurface, target);
  const targetIdFor = (index: number): string => `owner-motion-${index}`;
  const propsFor = (
    assignments: ReadonlyMap<string, unknown>,
    index: number,
  ): Record<string, unknown> =>
    applyAssignments(
      {
        id: targetIdFor(index),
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
    targetIdFor,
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
        targetId: targetIdFor(index),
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

const motionEffectSpec: GenerationSpec = (() => {
  const target: CoverageTarget = {
    specId: "motion-effects",
    declaration: "shape",
    rootPaths: ["enter", "emphasis", "exit"],
    variantDiscriminators: [
      { path: "enter", key: "kind", value: "entrance" },
      { path: "emphasis", key: "kind", value: "emphasis" },
      { path: "exit", key: "kind", value: "exit" },
    ],
    layoutContext: "canvas",
  };
  const slots = deriveCoverageSlots(publicSurface, target);
  const targetIdFor = (index: number): string => `motion-effects-${index}`;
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
          path !== "exit.preset" &&
          path !== "enter.kind" &&
          path !== "emphasis.kind" &&
          path !== "exit.kind" &&
          path !== "enter.type" &&
          path !== "emphasis.type" &&
          path !== "exit.type",
      ),
    );
    return applyAssignments(
      {
        id: targetIdFor(index),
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
    targetIdFor,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      return {
        props,
        targetId: targetIdFor(index),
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
    layoutContext: "canvas",
    extraSlots: [{ path: "style.opacity", values: [0.5, 0.9] }],
  };
  const placeholderSlots = deriveCoverageSlots(
    publicSurface,
    placeholderTarget,
  );
  const placeholderTargetId = (index: number): string => `placeholder-${index}`;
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
          border: { ...baseStroke },
          boxShadow: { ...baseShadow },
        },
      },
      assignments,
    );
    props["id"] = placeholderTargetId(index);
    return props;
  };
  const placeholderSpec: GenerationSpec = {
    id: "placeholder",
    declaration: "placeholder",
    capability: "placeholder",
    target: placeholderTarget,
    slots: placeholderSlots,
    singleton: false,
    targetIdFor: placeholderTargetId,
    propsFor: placeholderPropsFor,
    build(assignments, index) {
      const props = placeholderPropsFor(assignments, index);
      const definition = layoutDefinition(`placeholder-layout-${index}`);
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
        targetId: placeholderTargetId(index),
        masters: [],
        sharedMasterLayouts: [slideLayout(definition)],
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
    slots: deriveCoverageSlots(publicSurface, sectionTarget),
    singleton: false,
    targetIdFor: () => undefined,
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
  };
  const deckSlots = deriveCoverageSlots(publicSurface, deckTarget);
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
    targetIdFor: () => undefined,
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
    extraSlots: [
      { path: "delay", values: [0, 120] },
      { path: "each", values: [100, 250] },
    ],
  };
  const motionScopeSlots = deriveCoverageSlots(
    publicSurface,
    motionScopeTarget,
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
    targetIdFor: () => undefined,
    propsFor: (assignments) => motionScopePropsFor(assignments),
    build(assignments, index) {
      const props = motionScopePropsFor(assignments);
      const handle = createMotionScopeHandle();
      const scope = motionScope(handle, props as never).append(
        shape({
          id: `motion-shape-${index}`,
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
        shape({
          id: `motion-shape-b-${index}`,
          enter: fade({ duration: 200 }),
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
      slide({ id: `motion-step-slide-${index}` }).append(target),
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

/** Builds one coverage target per extracted public `*Options` bag. */
export function buildOptionCoverageTargets(
  surface: PublicTypeSurface = publicSurface,
): readonly OptionCoverageTarget[] {
  return Object.freeze(
    surface.options.map((option) => ({
      specId: `option:${option.module}:${option.typeName}`,
      module: option.module,
      typeName: option.typeName,
    })),
  );
}

/**
 * Explicit machine-checked exemption registry for every opaque SDK handle or host callback across
 * all public declarations and `*Options` bags. `certifyCoverage` validates every entry against the
 * real compiler type tree; missing, wrong-handle, or stale entries fail immediately.
 */
export const opaquePropertyExemptions: readonly OpaquePropertyExemption[] =
  Object.freeze([
    // Public declaration handles
    {
      owner: "decl:deck",
      path: "theme",
      handle: "Theme",
      reason: "Sealed Theme handle constructed via defineTheme",
    },
    {
      owner: "decl:slide-master",
      path: "theme",
      handle: "Theme",
      reason: "Sealed Theme handle constructed via defineTheme",
    },
    {
      owner: "decl:slide-layout",
      path: "layout",
      handle: "SlideLayoutDefinition",
      reason:
        "Sealed layout definition handle constructed via defineSlideLayout",
    },
    {
      owner: "decl:slide",
      path: "layout",
      handle: "SlideLayoutContainer",
      reason: "Sealed runtime SlideLayoutContainer reference",
    },
    {
      owner: "decl:slide",
      path: "layout",
      handle: "SlideLayoutDefinition",
      reason:
        "Sealed layout definition handle constructed via defineSlideLayout",
    },
    {
      owner: "decl:slide",
      path: "placeholders.*",
      handle: "CommonNode",
      reason:
        "Imperative placeholder fill expands into authored child CommonNodes",
    },
    {
      owner: "decl:slide",
      path: "placeholders.*[]",
      handle: "CommonNode",
      reason:
        "Imperative placeholder fill array expands into authored child CommonNodes",
    },
    ...(
      [
        "box",
        "shape",
        "line",
        "group",
        "image",
        "video",
        "table",
        "chart",
        "text",
        "placeholder",
      ] as const
    ).map((kind): OpaquePropertyExemption => ({
      owner: `decl:${kind}`,
      path: "morphKey",
      handle: "MorphKey",
      reason: "Sealed cross-slide morph identity token",
    })),
    {
      owner: "decl:image",
      path: "src",
      handle: "Uint8Array",
      reason: "Binary raster payload bytes",
    },
    {
      owner: "decl:video",
      path: "src",
      handle: "Uint8Array",
      reason: "Binary video payload bytes",
    },
    {
      owner: "decl:video",
      path: "poster",
      handle: "Uint8Array",
      reason: "Binary poster image bytes",
    },
    {
      owner: "decl:audio",
      path: "src",
      handle: "Uint8Array",
      reason: "Binary audio payload bytes",
    },
    {
      owner: "decl:audio",
      path: "poster",
      handle: "Uint8Array",
      reason: "Binary poster image bytes",
    },
    {
      owner: "decl:comment",
      path: "createdAt",
      handle: "Date",
      reason: "Host JavaScript Date timestamp instance",
    },
    {
      owner: "decl:motion-scope",
      path: "scope",
      handle: "MotionScopeHandle",
      reason:
        "Sealed motion scope handle constructed via createMotionScopeHandle",
    },
    {
      owner: "decl:mount",
      path: "node",
      handle: "CommonNode",
      reason: "React Mount bridge attaches an imperative CommonNode",
    },
    {
      owner: "decl:mount",
      path: "node[]",
      handle: "CommonNode",
      reason: "React Mount bridge attaches imperative CommonNodes",
    },
    {
      owner: "decl:mount",
      path: "slot",
      handle: "CommonContainer",
      reason: "React Mount bridge targets an imperative CommonContainer",
    },
    // Public *Options host handles (FontProvider, Date, AbortSignal)
    ...(
      [
        "root:ResolveOptions",
        "root:BuildOptions",
        "root:PreviewOptions",
        "preview:PreviewOptions",
        "node:NodeResolveOptions",
        "node:NodeBuildOptions",
        "node:NodePreviewOptions",
        "node:BuildFromSourceOptions",
        "node:PreviewFromSourceOptions",
        "node:ResolveFromSourceOptions",
      ] as const
    ).flatMap((optionKey): readonly OpaquePropertyExemption[] => [
      {
        owner: `opt:${optionKey}`,
        path: "fonts[]",
        handle: "FontProvider",
        reason: "Host font-provider callback adapter",
      },
      {
        owner: `opt:${optionKey}`,
        path: "referenceDate",
        handle: "Date",
        reason: "Host JavaScript Date instance",
      },
      {
        owner: `opt:${optionKey}`,
        path: "signal",
        handle: "AbortSignal",
        reason: "Host AbortSignal cancellation token",
      },
    ]),
    ...(
      [
        "root:EmitOptions",
        "root:ImportOptions",
        "preview:PaintOptions",
        "node:PngPaintOptions",
        "react:ExpandDocumentOptions",
        "react:ExpandFragmentOptions",
        "react:AppendJSXOptions",
      ] as const
    ).map((optionKey): OpaquePropertyExemption => ({
      owner: `opt:${optionKey}`,
      path: "signal",
      handle: "AbortSignal",
      reason: "Host AbortSignal cancellation token",
    })),
  ]);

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
// Single-property perturbation probes (ALL non-baseline discrete values)
// ---------------------------------------------------------------------------

export type PerturbationProbeDefinition = PerturbationProbe;

export type PerturbationDefaultSynonym = DefaultSynonym;

function canonicalValueKey(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

/**
 * Builds a case whose authored props genuinely omit `path`, so default-synonym checks compare the
 * explicit value against the real omitted declaration instead of a detached metadata map.
 */
export function buildOmissionFragment(
  spec: GenerationSpec,
  path: string,
  index = 0,
): CaseFragment {
  const fragment = spec.build(new Map([[path, omitProperty]]), index);
  if (readValueAtPath(fragment.props, path) !== undefined) {
    throw new Error(
      `Spec ${JSON.stringify(spec.id)} did not omit ${JSON.stringify(path)} from its authored props.`,
    );
  }
  return fragment;
}

/**
 * Builds single-property perturbation probes across every authored declaration and layout context.
 * Every discrete enum / literal union property tests ALL non-baseline discrete values (zero
 * `[first, last]` sampling).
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
    const baseProps = spec.propsFor(new Map(), 0);
    const baseOmitsPath = readValueAtPath(baseProps, path) === undefined;
    probes.set(id, {
      id,
      declaration: spec.declaration,
      path,
      baselineKey: specId,
      candidates,
      base: () => spec.build(new Map(), 0),
      ...(baseOmitsPath
        ? {}
        : { omit: () => buildOmissionFragment(spec, path) }),
      perturb: (value) => spec.build(new Map([[path, value]]), 0),
    });
  };

  // Every derived slot on every spec gets a perturbation probe over ALL non-baseline discrete values.
  // For `shape-flex-child` / `shape-grid-child` (which only test flex/grid item layout overrides on
  // `shape`) and `chart-data-table-toggle` / `chart-details`, only probe their own distinct axes so
  // we don't repeat identical `style.*` probes already tested on `shape` / `chart`.
  const layoutOnlySpecs = new Set(["shape-flex-child", "shape-grid-child"]);
  const layoutItemPaths = new Set([
    "style.alignSelf",
    "style.justifySelf",
    "style.position",
    "style.flexGrow",
    "style.flexShrink",
    "style.flexBasis",
    "style.gridColumn",
    "style.gridRow",
    "style.opacity",
  ]);
  for (const spec of specs.values()) {
    const baseProps = spec.propsFor(new Map(), 0);
    const presencePaths = new Set(spec.target.presencePaths ?? []);
    for (const slot of spec.slots) {
      if (presencePaths.has(slot.path)) continue;
      if (layoutOnlySpecs.has(spec.id) && !layoutItemPaths.has(slot.path)) {
        continue;
      }
      if (
        spec.id === "chart-data-table-toggle" &&
        slot.path === "displayBlanksAs"
      ) {
        continue;
      }
      const baseValue = readValueAtPath(baseProps, slot.path);
      const distinct = slot.values.filter(
        (value) => canonicalValueKey(value) !== canonicalValueKey(baseValue),
      );
      if (distinct.length === 0) continue;
      probe(spec.id, slot.path, distinct);
    }
  }

  // Cross-mode layout rejection probes and representative scalar probes.
  probe("box-block", "style.display", ["flex", "grid", "none"]);
  probe("box-block", "style.padding", [8]);
  probe("box-block", "style.flexDirection", ["column"]);
  probe("box-block", "style.gridTemplateColumns", ["120px 120px"]);
  probe("box-block", "style.gap", [8]);
  probe("box-flex", "style.gap", [12]);
  probe("box-flex", "style.gridTemplateColumns", ["120px 120px"]);
  probe("box-grid", "style.gridTemplateColumns", ["120px 1fr"]);
  probe("box-grid", "style.gridTemplateRows", ["90px 90px"]);
  probe("box-grid", "style.rowGap", [8]);
  probe("box-grid", "style.flexDirection", ["column"]);
  probe("box-grid", "style.justifyContent", ["center", "space-between"]);
  probe("shape-flex-child", "style.flexBasis", [80]);
  probe("shape-grid-child", "style.gridColumn", [2]);
  probe("shape", "style.flexGrow", [1]);

  // Footer override slots, master/layout placeholder slots, and bound native placeholders.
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
      baselineKey: "custom:master-slot",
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
      baselineKey: "custom:layout-slot",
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
        : { display: "grid" as const, gridTemplateColumns: "1fr 1fr" };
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
        baselineKey: `custom:bound-placeholder-${parentMode}`,
        candidates,
        base: () => boundPlaceholderContainerFragment(parentMode, {}),
        perturb: (value) =>
          boundPlaceholderContainerFragment(parentMode, { [key]: value }),
      });
    }
  }

  // Override `motion` probes on static specs with an animated baseline so `motion: false` visibly
  // disables the entrance while `motion: true` remains the sole default synonym.
  for (const specId of [
    "box-block",
    "box-flex",
    "box-grid",
    "chart",
    "group",
    "image",
    "line",
    "paragraph",
    "shape",
    "table",
    "text",
  ] as const) {
    const spec = specs.get(specId);
    if (spec === undefined) continue;
    const withEnter = (extra?: readonly [string, unknown]): CaseFragment => {
      const entries: [string, unknown][] = [["enter", fade({ duration: 200 })]];
      if (extra !== undefined) entries.push([extra[0], extra[1]]);
      return spec.build(new Map(entries), 0);
    };
    registerCustomProbe({
      id: `${specId}:motion`,
      declaration: spec.declaration,
      path: "motion",
      baselineKey: `${specId}:motion-animated`,
      candidates: [false, true],
      base: () => withEnter(),
      omit: () => withEnter(),
      perturb: (value) => withEnter(["motion", value]),
    });
  }

  // Override `style.position` probes on flow items with a relative offset baseline so `"absolute"`
  // alters layout and `"static"` raises `BuildError` (offsets forbidden on static elements).
  for (const specId of ["shape-flex-child", "shape-grid-child"] as const) {
    const spec = specs.get(specId);
    if (spec === undefined) continue;
    const host = specId === "shape-flex-child" ? flexHost : gridHost;
    const buildPositionFragment = (
      positionValue: "relative" | "absolute" | "static",
    ): CaseFragment => {
      const itemStyle = {
        width: specId === "shape-flex-child" ? 160 : 120,
        height: 80,
        position: positionValue,
        left: 12,
        background: "#2563EB",
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
      };
      const props = { id: `${specId}-pos-0`, style: itemStyle };
      return {
        props,
        targetId: props.id,
        masters: [],
        slides: host(shape(props as never), 0, `${specId}-pos`),
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("shape", props),
      };
    };
    registerCustomProbe({
      id: `${specId}:style.position`,
      declaration: "shape",
      path: "style.position",
      baselineKey: `${specId}:position-offset`,
      candidates: ["absolute", "static"],
      base: () => buildPositionFragment("relative"),
      perturb: (value) =>
        buildPositionFragment(value as "relative" | "absolute" | "static"),
    });
  }

  // Override `shape-flex-child:style.flexShrink` with an overflowing flex host so `flexShrink: 0`
  // and `flexShrink: 2` both visibly alter item widths compared with the default `flexShrink: 1`.
  {
    const buildShrinkFragment = (flexShrink?: number): CaseFragment => {
      const itemStyle = {
        width: 160,
        height: 80,
        background: "#2563EB",
        border: { ...baseStroke },
        textStroke: { ...baseStroke },
        textShadow: { ...baseShadow },
        boxShadow: { ...baseShadow },
        ...(flexShrink === undefined ? {} : { flexShrink }),
      };
      const props = { id: "shape-flex-child-shrink-0", style: itemStyle };
      const page = slide({ id: "shape-flex-child-shrink-slide-0" }).append(
        box({
          id: "shape-flex-child-shrink-host-0",
          style: {
            display: "flex",
            flexDirection: "row",
            flexWrap: "nowrap",
            position: "absolute",
            left: 32,
            top: 32,
            width: 240,
            height: 180,
            gap: 8,
            background: "#EFF6FF",
          },
        }).append(
          shape(props as never),
          shape({
            id: "shape-flex-child-shrink-sibling-0",
            style: { width: 160, height: 40, background: "#059669" },
          }),
        ),
      );
      return {
        props,
        targetId: props.id,
        masters: [],
        slides: [page],
        sections: [],
        deckProps: defaultDeckProps,
        summary: nodeSummary("shape", props),
      };
    };
    registerCustomProbe({
      id: "shape-flex-child:style.flexShrink",
      declaration: "shape",
      path: "style.flexShrink",
      baselineKey: "shape-flex-child:shrink-overflow",
      candidates: [0, 2],
      base: () => buildShrinkFragment(),
      perturb: (value) => buildShrinkFragment(value as number),
    });
  }

  // Self-alignment probes use an auto-sized child inside a stretching parent, so `"center"` visibly
  // moves the item and only the true omission defaults `"auto"` / `"stretch"` stay identical to
  // omission instead of being masked by a centered host.
  const selfAlignmentFragment = (
    mode: "flex" | "grid",
    overrides: Readonly<Record<string, string>>,
  ): CaseFragment => {
    const itemStyle = {
      minWidth: 40,
      minHeight: 20,
      background: "#2563EB",
      ...overrides,
    };
    const props = { id: `shape-${mode}-self-align-0`, style: itemStyle };
    const hostStyle =
      mode === "flex"
        ? ({
            display: "flex",
            flexDirection: "row",
            flexWrap: "nowrap",
            alignItems: "stretch",
            position: "absolute",
            left: 32,
            top: 32,
            width: 480,
            height: 180,
            gap: 8,
            background: "#EFF6FF",
          } as const)
        : ({
            display: "grid",
            gridTemplateColumns: "200px 200px",
            gridTemplateRows: "100px 100px",
            alignItems: "stretch",
            justifyItems: "stretch",
            position: "absolute",
            left: 32,
            top: 32,
            width: 440,
            height: 220,
            gap: 8,
            background: "#EFF6FF",
          } as const);
    const page = slide({ id: `shape-${mode}-self-align-slide-0` }).append(
      box({ id: `shape-${mode}-self-align-host-0`, style: hostStyle }).append(
        shape(props as never),
      ),
    );
    return {
      props,
      targetId: props.id,
      masters: [],
      slides: [page],
      sections: [],
      deckProps: defaultDeckProps,
      summary: nodeSummary("shape", props),
    };
  };
  for (const [specId, mode, property] of [
    ["shape-flex-child", "flex", "alignSelf"],
    ["shape-grid-child", "grid", "alignSelf"],
    ["shape-grid-child", "grid", "justifySelf"],
  ] as const) {
    const existing = probes.get(`${specId}:style.${property}`);
    if (existing === undefined) continue;
    registerCustomProbe({
      id: existing.id,
      declaration: "shape",
      path: `style.${property}`,
      baselineKey: `custom:${specId}:${property}`,
      candidates: existing.candidates,
      base: () => selfAlignmentFragment(mode, {}),
      perturb: (value) =>
        selfAlignmentFragment(mode, { [property]: String(value) }),
    });
  }

  // Representative continuous-scalar probes (all discrete slots are already probed in full above).
  probe("shape", "style.opacity", [0.4]);
  probe("shape", "style.rotate", [15]);
  probe("shape", "style.borderRadius", [12]);
  probe("line", "stroke.width", [3]);
  probe("image", "crop.left", [0.25]);
  probe("image", "alt", ["替代文本"]);
  probe("image", "style.opacity", [0.6]);
  probe("video", "volume", [0.5]);
  probe("audio", "volume", [0.5]);
  probe("comment", "author", ["Émile Zola"]);
  probe("comment", "initials", ["EZ"]);
  probe("comment", "position.x", [48]);
  probe("slide", "advanceAfter", [2500]);
  probe("placeholder", "style.opacity", [0.6]);
  probe("deck", "width", [1024]);
  probe("deck", "height", [540]);
  probe("deck", "title", ["Perturbed deck"]);
  probe("section", "name", ["Appendix"]);
  probe("motion-scope", "delay", [50]);
  probe("motion-scope", "each", [200]);
  probe("motion-step", "n", [3]);

  return Object.freeze(
    [...probes.values()].sort((left, right) => left.id.localeCompare(right.id)),
  );
}

function synonymsFor(
  specIds: readonly string[],
  entries: readonly (readonly [path: string, value: unknown])[],
): readonly PerturbationDefaultSynonym[] {
  const result: PerturbationDefaultSynonym[] = [];
  for (const specId of specIds) {
    for (const [path, value] of entries) {
      result.push({ probeId: `${specId}:${path}`, path, value });
    }
  }
  return result;
}

function footerStyleSynonyms(
  prefix: string,
): readonly (readonly [string, unknown])[] {
  return [
    [`${prefix}.style.color`, "tx1"],
    [`${prefix}.style.eastAsianFontFamily`, "minor"],
    [`${prefix}.style.fontFamily`, "minor"],
    [`${prefix}.style.fontStyle`, "normal"],
    [`${prefix}.style.fontWeight`, "normal"],
    [`${prefix}.style.textStroke.style`, "solid"],
    [`${prefix}.style.textTransform`, "none"],
    [`${prefix}.style.textWrap`, "normal"],
    [`${prefix}.style.verticalAlign`, "middle"],
  ];
}

function chartSubStyleSynonyms(
  prefix: string,
): readonly (readonly [string, unknown])[] {
  return [
    [`${prefix}.style.color`, "tx1"],
    [`${prefix}.style.eastAsianFontFamily`, "minor"],
    [`${prefix}.style.fontFamily`, "minor"],
    [`${prefix}.style.fontStyle`, "normal"],
    [`${prefix}.style.fontWeight`, "normal"],
    [`${prefix}.style.textStroke.style`, "solid"],
    [`${prefix}.style.verticalAlign`, "top"],
  ];
}

const commonTextSpecs = [
  "box-block",
  "box-flex",
  "box-grid",
  "cell",
  "chart",
  "date-time",
  "deck",
  "group",
  "paragraph",
  "row",
  "shape",
  "slide-layout",
  "slide-master",
  "slide-number",
  "slide",
  "span",
  "sub",
  "sup",
  "table",
  "text",
] as const;

const allTextSpecs = [...commonTextSpecs, "notes"] as const;

/**
 * Explicit registry of values proven at runtime to produce byte-identical emitted output and
 * identical resolved projection compared to omitting the property. Every entry is checked live
 * against `omit()`; any stale or non-equivalent entry throws `LyingDefaultSynonymError`.
 */
export const perturbationDefaultSynonyms: readonly PerturbationDefaultSynonym[] =
  Object.freeze([
    // Shared text defaults (theme minor fonts, tx1/dk1 color, normal weight/style/transform/wrap, solid stroke).
    ...synonymsFor(allTextSpecs, [
      ["style.eastAsianFontFamily", "minor"],
      ["style.fontFamily", "minor"],
      ["style.fontStyle", "normal"],
      ["style.fontWeight", "normal"],
      ["style.textStroke.style", "solid"],
    ]),
    ...synonymsFor(commonTextSpecs, [["style.color", "tx1"]]),
    ...synonymsFor(
      allTextSpecs.filter((specId) => specId !== "chart"),
      [["style.textTransform", "none"]],
    ),
    ...synonymsFor(
      [
        "box-block",
        "box-flex",
        "box-grid",
        "deck",
        "group",
        "notes",
        "shape",
        "slide-layout",
        "slide-master",
        "slide",
        "text",
      ],
      [["style.textWrap", "normal"]],
    ),
    ...synonymsFor(
      [
        "box-block",
        "box-flex",
        "box-grid",
        "chart",
        "deck",
        "group",
        "notes",
        "slide-layout",
        "slide-master",
        "text",
      ],
      [["style.verticalAlign", "top"]],
    ),
    ...synonymsFor(
      ["cell", "row", "shape", "table"],
      [["style.verticalAlign", "middle"]],
    ),
    ...synonymsFor(
      ["notes"],
      [
        ["style.align", "left"],
        ["style.color", "dk1"],
        ["style.textDecoration", "none"],
      ],
    ),
    // Visual, border, flip, and motion defaults.
    ...synonymsFor(
      ["cell", "image", "row", "table", "text", "video"],
      [["style.background", "none"]],
    ),
    ...synonymsFor(
      [
        "box-block",
        "box-flex",
        "box-grid",
        "cell",
        "image",
        "placeholder",
        "row",
        "shape",
        "table",
        "text",
        "video",
      ],
      [["style.border.style", "solid"]],
    ),
    ...synonymsFor(
      [
        "box-block",
        "box-flex",
        "box-grid",
        "group",
        "image",
        "shape",
        "text",
        "video",
      ],
      [
        ["style.flipH", false],
        ["style.flipV", false],
      ],
    ),
    ...synonymsFor(
      [
        "box-block",
        "box-flex",
        "box-grid",
        "chart",
        "group",
        "image",
        "line",
        "motion-scope",
        "paragraph",
        "shape",
        "table",
        "text",
      ],
      [["motion", true]],
    ),
    // Layout defaults (CSS flex/grid defaults and parent-inherited alignSelf/justifySelf).
    ...synonymsFor(
      ["box-flex", "box-grid"],
      [
        ["style.alignContent", "stretch"],
        ["style.alignItems", "stretch"],
      ],
    ),
    ...synonymsFor(
      ["box-flex"],
      [
        ["style.justifyContent", "flex-start"],
        ["style.justifyContent", "start"],
      ],
    ),
    ...synonymsFor(
      ["box-grid"],
      [
        ["style.columnGap", 0],
        ["style.justifyItems", "stretch"],
      ],
    ),
    ...synonymsFor(
      ["shape-flex-child"],
      [
        ["style.flexGrow", 0],
        ["style.alignSelf", "auto"],
        ["style.alignSelf", "stretch"],
      ],
    ),
    ...synonymsFor(
      ["shape-grid-child"],
      [
        ["style.gridRow", 1],
        ["style.alignSelf", "auto"],
        ["style.alignSelf", "stretch"],
        ["style.justifySelf", "auto"],
        ["style.justifySelf", "stretch"],
      ],
    ),
    // Media, line, date-time, slide, master, placeholder, and chart defaults.
    ...synonymsFor(
      ["audio", "video"],
      [
        ["autoPlay", false],
        ["loop", false],
        ["muted", false],
      ],
    ),
    ...synonymsFor(["audio"], [["hideDuringShow", false]]),
    ...synonymsFor(["video"], [["fit", "fill"]]),
    ...synonymsFor(["image", "video"], [["geometry", "rect"]]),
    ...synonymsFor(["line"], [["stroke.style", "solid"]]),
    ...synonymsFor(["date-time"], [["format", "datetimeFigureOut"]]),
    ...synonymsFor(
      ["slide"],
      [
        ["hidden", false],
        ["showMasterShapes", true],
      ],
    ),
    ...synonymsFor(
      ["slide", "slide-date-time-placeholder"],
      [["dateTime.size", "half"], ...footerStyleSynonyms("dateTime")],
    ),
    ...synonymsFor(
      ["slide", "slide-footer-placeholder"],
      [["footer.size", "quarter"], ...footerStyleSynonyms("footer")],
    ),
    ...synonymsFor(
      ["slide", "slide-number-placeholder"],
      [["slideNumber.size", "quarter"], ...footerStyleSynonyms("slideNumber")],
    ),
    ...synonymsFor(
      ["layout-date-time-placeholder", "master-date-time-placeholder"],
      [
        ["footerPlaceholders.dateTime.size", "half"],
        ...footerStyleSynonyms("footerPlaceholders.dateTime"),
      ],
    ),
    ...synonymsFor(
      ["layout-footer-placeholder", "master-footer-placeholder"],
      [
        ["footerPlaceholders.footer.size", "quarter"],
        ...footerStyleSynonyms("footerPlaceholders.footer"),
      ],
    ),
    ...synonymsFor(
      ["layout-slide-number-placeholder", "master-slide-number-placeholder"],
      [
        ["footerPlaceholders.slideNumber.size", "quarter"],
        ...footerStyleSynonyms("footerPlaceholders.slideNumber"),
      ],
    ),
    ...synonymsFor(
      ["layout-placeholders", "master-placeholders"],
      [["placeholders.slot.hasCustomPrompt", false]],
    ),
    ...synonymsFor(
      ["slide-master"],
      [
        ["textStyles.bodyStyle.1.textTransform", "none"],
        ["textStyles.otherStyle.1.textTransform", "none"],
        ["textStyles.titleStyle.1.textTransform", "none"],
      ],
    ),
    ...synonymsFor(["chart-data-table-toggle"], [["dataTable", false]]),
    ...synonymsFor(
      ["chart"],
      [
        ["legend.overlay", false],
        ["title.overlay", false],
        ["title.style.textTransform", "none"],
        ...chartSubStyleSynonyms("dataTable"),
        ...chartSubStyleSynonyms("legend"),
        ...chartSubStyleSynonyms("title"),
      ],
    ),
  ]);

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
    probe("chart", "style.width", numberBoundaryValues),
    probe(
      "chart",
      "groups",
      arrayBoundaryVariants(chartGroup, chartGroup, chartGroup),
    ),
    probe("deck", "width", numberBoundaryValues),
    probe("deck", "height", numberBoundaryValues),
    probe("deck", "title", stringBoundaryValues),
  ]);
}
