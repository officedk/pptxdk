/**
 * Minimal legal authoring templates for every public declaration and container context.
 *
 * The templates consume the public type tree extracted from the built `@officedk/pptxdk`
 * declarations. Each template exposes a pruned coverage model: only paths that the generator will
 * independently vary. The coverage certifier consumes the same model without importing this module
 * or the generator, so it can enumerate the theoretical tuple universe on its own.
 */
import {
  defineSlideLayout,
  fade,
  transitions,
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
  type PublicObjectNode,
  type PublicPropertyField,
  type PublicTypeNode,
} from "../public-type-extractor/extract-public-types.ts";
import {
  arrayBoundaryVariants,
  boundaryValuesForScalar,
  numberBoundaryValues,
  stringBoundaryValues,
} from "./boundary-values.ts";

/** One independently assignable property path and the values the generator may select. */
export type CoverageSlot = {
  readonly path: string;
  readonly values: readonly unknown[];
};

/**
 * Pruned coverage model. Leaf literal unions carry exactly the values that take part in the
 * `t`-way matrix; array nodes represent one generated element at index `0`.
 */
export type CoverageModel = PublicObjectNode;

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
  readonly model: CoverageModel;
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

function collectPathNodes(
  node: PublicTypeNode,
  segments: readonly string[],
  depth: number,
  out: PublicTypeNode[],
): void {
  if (depth >= segments.length) {
    out.push(node);
    return;
  }
  const segment = segments[depth]!;
  switch (node.kind) {
    case "object": {
      const field = node.properties.find(
        (candidate) => candidate.name === segment,
      );
      if (field !== undefined) {
        collectPathNodes(field.type, segments, depth + 1, out);
      } else if (node.indexValue !== undefined) {
        collectPathNodes(node.indexValue, segments, depth + 1, out);
      }
      return;
    }
    case "array": {
      if (/^\d+$/u.test(segment)) {
        collectPathNodes(node.element, segments, depth + 1, out);
      }
      return;
    }
    case "union": {
      for (const member of node.members) {
        collectPathNodes(member, segments, depth, out);
      }
      return;
    }
    case "literal":
    case "scalar":
    case "null":
    case "never":
    case "opaque":
    case "tuple":
    case "cycle":
      return;
  }
}

function resolvePublicPath(
  root: PublicTypeNode,
  path: string,
): readonly PublicTypeNode[] {
  const out: PublicTypeNode[] = [];
  collectPathNodes(root, parsePath(path), 0, out);
  return out;
}

function canonicalValueKey(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

/** Literal and boolean leaf values reachable without descending into object payloads. */
function literalLeafValues(
  nodes: readonly PublicTypeNode[],
): readonly unknown[] {
  const values = new Map<string, unknown>();
  const visit = (node: PublicTypeNode): void => {
    if (node.kind === "literal") {
      values.set(canonicalValueKey(node.value), node.value);
      return;
    }
    if (node.kind === "scalar" && node.scalar === "boolean") {
      values.set("boolean:false", false);
      values.set("boolean:true", true);
      return;
    }
    if (node.kind === "union") {
      for (const member of node.members) visit(member);
    }
  };
  for (const node of nodes) visit(node);
  return [...values.values()].sort((left, right) =>
    canonicalValueKey(left).localeCompare(canonicalValueKey(right)),
  );
}

type ScalarDomain = Readonly<Record<string, readonly unknown[]>>;

/**
 * Numeric representative domains for scalar slots. The full boundary sweep lives in
 * `boundary-values.ts`; the `t`-way matrix uses two orthogonal states per scalar so it stays
 * tractable while still crossing the slot with every discrete property.
 */
const scalarDomains: ScalarDomain = {
  advanceAfter: [0, 2500],
  "crop.left": [0, 0.25],
  "crop.top": [0, 0.25],
  each: [100, 250],
  delay: [0, 120],
  n: [1, 2],
  "position.x": [24, 48],
  "style.aspectRatio": [1, 2],
  "style.borderRadius": [0, 12],
  "style.bottom": [0, 24],
  "style.columnGap": [0, 12],
  "style.flex": [0, 1],
  "style.flexBasis": [0, 100],
  "style.flexGrow": [0, 1],
  "style.flexShrink": [0, 2],
  "style.fontSize": [12, 24],
  "style.gap": [0, 12],
  "style.gridColumn": [1, 2],
  "style.gridRow": [1, 2],
  "style.height": [120, 240],
  "style.left": [0, 24],
  "style.letterSpacing": [0, 2],
  "style.lineHeight": [1.2, 1.6],
  "style.marginBottom": [0, 8],
  "style.marginLeft": [0, 8],
  "style.marginRight": [0, 8],
  "style.marginTop": [0, 8],
  "style.opacity": [0.5, 0.9],
  "style.paddingBottom": [0, 8],
  "style.paddingLeft": [0, 8],
  "style.paddingRight": [0, 8],
  "style.paddingTop": [0, 8],
  "style.right": [0, 24],
  "style.rotate": [0, 15],
  "style.rowGap": [0, 12],
  "style.spacingAfter": [0, 8],
  "style.top": [0, 24],
  "style.width": [160, 280],
  "style.zIndex": [0, 5],
  "transition.duration": [200, 500],
  volume: [0.5, 1],
};

export function coverageSlotsForPaths(
  root: PublicTypeNode,
  paths: readonly string[],
  explicit: readonly CoverageSlot[] = [],
): readonly CoverageSlot[] {
  const slots = new Map<string, CoverageSlot>();
  const explicitPaths = new Set(explicit.map((slot) => slot.path));
  for (const path of paths) {
    if (explicitPaths.has(path)) continue;
    const nodes = resolvePublicPath(root, path);
    if (nodes.length === 0) {
      throw new Error(
        `Coverage path ${JSON.stringify(path)} does not exist in the public type tree.`,
      );
    }
    const scalar = scalarDomains[path];
    if (scalar !== undefined) {
      slots.set(path, { path, values: scalar });
      continue;
    }
    const literals = literalLeafValues(nodes);
    if (literals.length > 0) {
      slots.set(path, { path, values: literals });
      continue;
    }
    throw new Error(
      `Coverage path ${JSON.stringify(path)} resolves to no literal or configured scalar domain.`,
    );
  }
  for (const slot of explicit) slots.set(slot.path, slot);
  return [...slots.values()].sort((left, right) =>
    left.path.localeCompare(right.path),
  );
}

type SyntheticTypeId = () => number;

function makeLiteralNode(value: unknown, typeId: number): PublicTypeNode {
  return { kind: "literal", typeId, value: value as string | number | boolean };
}

type MutableObject = {
  kind: "object";
  typeId: number;
  properties: Map<string, PublicPropertyField>;
  indexValue?: PublicTypeNode | undefined;
};

type MutableArray = {
  kind: "array";
  typeId: number;
  element: PublicTypeNode;
};

type MutableNode = MutableObject | MutableArray | PublicTypeNode;

function isMutableObject(node: MutableNode): node is MutableObject {
  return (
    node.kind === "object" &&
    "properties" in node &&
    node.properties instanceof Map
  );
}

function isMutableArray(node: MutableNode): node is MutableArray {
  return node.kind === "array" && "element" in node;
}

function newObjectNode(nextSyntheticTypeId: SyntheticTypeId): MutableObject {
  return {
    kind: "object",
    typeId: nextSyntheticTypeId(),
    properties: new Map(),
  };
}

function newArrayNode(nextSyntheticTypeId: SyntheticTypeId): MutableArray {
  return {
    kind: "array",
    typeId: nextSyntheticTypeId(),
    element: newObjectNode(nextSyntheticTypeId) as unknown as PublicTypeNode,
  };
}

function setModelPath(
  root: MutableObject,
  segments: readonly string[],
  value: unknown,
  nextSyntheticTypeId: SyntheticTypeId,
): void {
  let current: MutableNode = root;
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]!;
    const last = index === segments.length - 1;
    const numeric = /^\d+$/u.test(segment);
    if (numeric) {
      if (!isMutableArray(current))
        throw new Error(`Path segment ${segment} expects an array.`);
      if (last) {
        current.element = makeLiteralNode(value, nextSyntheticTypeId());
        return;
      }
      if (
        !isMutableArray(current.element) &&
        !(
          current.element.kind === "object" &&
          isMutableObject(current.element as MutableNode)
        )
      ) {
        current.element = newObjectNode(
          nextSyntheticTypeId,
        ) as unknown as PublicTypeNode;
      }
      current = current.element as MutableNode;
      continue;
    }
    if (!isMutableObject(current))
      throw new Error(`Path segment ${segment} expects an object.`);
    const existing = current.properties.get(segment);
    if (last) {
      current.properties.set(segment, {
        name: segment,
        optional: false,
        type: makeLiteralNode(value, nextSyntheticTypeId()),
      });
      return;
    }
    let next = existing?.type as MutableNode | undefined;
    if (next === undefined) {
      next = (
        /^\d+$/u.test(segments[index + 1] ?? "")
          ? newArrayNode(nextSyntheticTypeId)
          : newObjectNode(nextSyntheticTypeId)
      ) as MutableNode;
      current.properties.set(segment, {
        name: segment,
        optional: false,
        type: next as unknown as PublicTypeNode,
      });
    }
    current = next;
  }
}

function finalizeModel(node: MutableNode): PublicTypeNode {
  if (isMutableArray(node)) {
    node.element = finalizeModel(node.element as MutableNode);
    return { kind: "array", typeId: node.typeId, element: node.element };
  }
  if (isMutableObject(node)) {
    const properties = [...node.properties.values()]
      .map((field) => ({
        name: field.name,
        optional: false,
        type: finalizeModel(field.type as MutableNode),
      }))
      .sort((left, right) => left.name.localeCompare(right.name));
    return { kind: "object", typeId: node.typeId, properties };
  }
  return node;
}

export function buildCoverageModel(
  slots: readonly CoverageSlot[],
): CoverageModel {
  let syntheticTypeId = -1;
  const nextSyntheticTypeId: SyntheticTypeId = () => syntheticTypeId--;
  const root = newObjectNode(nextSyntheticTypeId);
  for (const slot of slots) {
    setModelPath(
      root,
      parsePath(slot.path),
      slot.values[0],
      nextSyntheticTypeId,
    );
  }
  // Replace the first placeholder value with a literal union of the complete domain.
  const replaceDomains = (node: MutableNode, prefix: string): void => {
    if (isMutableArray(node)) {
      replaceDomains(node.element as MutableNode, `${prefix}[0]`);
      return;
    }
    if (!isMutableObject(node)) return;
    for (const [name, field] of node.properties) {
      const path = prefix === "" ? name : `${prefix}.${name}`;
      const slot = slots.find((candidate) => candidate.path === path);
      if (slot !== undefined) {
        const members = slot.values.map((value) =>
          makeLiteralNode(value, nextSyntheticTypeId()),
        );
        node.properties.set(name, {
          name,
          optional: false,
          type:
            members.length === 1
              ? members[0]!
              : {
                  kind: "union",
                  typeId: nextSyntheticTypeId(),
                  members,
                },
        });
      } else {
        replaceDomains(field.type as MutableNode, path);
      }
    }
  };
  replaceDomains(root, "");
  return finalizeModel(root) as CoverageModel;
}

/** Independent model walker used by the generator only; the certifier re-implements its own. */
export function slotsFromModel(model: PublicTypeNode): readonly CoverageSlot[] {
  const slots: CoverageSlot[] = [];
  const visit = (node: PublicTypeNode, path: string): void => {
    if (node.kind === "literal") {
      slots.push({ path, values: [node.value] });
      return;
    }
    if (node.kind === "union") {
      const members = node.members.filter(
        (member) => member.kind === "literal",
      );
      if (members.length === node.members.length && members.length > 0) {
        slots.push({
          path,
          values: (
            members as Extract<PublicTypeNode, { kind: "literal" }>[]
          ).map((member) => member.value),
        });
        return;
      }
      for (const member of node.members) visit(member, path);
      return;
    }
    if (node.kind === "array") {
      visit(node.element, `${path}[0]`);
      return;
    }
    if (node.kind === "object") {
      for (const field of node.properties) {
        visit(field.type, path === "" ? field.name : `${path}.${field.name}`);
      }
    }
  };
  visit(model, "");
  return slots.filter((slot) => slot.path !== "");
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
  readonly declarationRoot: PublicTypeNode;
  readonly slotPaths: readonly string[];
  readonly explicitSlots?: readonly CoverageSlot[];
  readonly baseProps: Readonly<Record<string, unknown>>;
  readonly create: (
    props: Record<string, unknown>,
    index: number,
  ) => CommonNode;
  readonly wrap: (target: CommonNode, index: number) => readonly CommonNode[];
}): GenerationSpec {
  const slots = coverageSlotsForPaths(
    options.declarationRoot,
    options.slotPaths,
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
    model: buildCoverageModel(slots),
    slots,
    singleton: false,
    propsFor,
    build(assignments, index) {
      const props = propsFor(assignments, index);
      const target = options.create(props, index);
      return {
        props,
        masters: [],
        slides: options.wrap(target, index),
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

const declarationTrees = new Map<string, PublicObjectNode>();
for (const declaration of publicSurface.declarations) {
  const props = declaration.vanilla?.props ?? declaration.react?.props;
  if (props !== undefined) declarationTrees.set(declaration.kind, props);
}

function declarationRoot(kind: string): PublicObjectNode {
  const root = declarationTrees.get(kind);
  if (root === undefined) {
    throw new Error(`No public declaration tree for ${JSON.stringify(kind)}.`);
  }
  return root;
}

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
    declarationRoot: declarationRoot("chart"),
    slotPaths: slots,
    explicitSlots: [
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
    }).append(target),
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
  },
};

const shapeSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "shape",
    declaration: "shape",
    capability: "shape",
    declarationRoot: declarationRoot("shape"),
    slotPaths: [
      "geometry",
      "style.background",
      "style.border.style",
      "style.color",
      "style.align",
      "style.fontStyle",
      "style.fontWeight",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
      "style.flipH",
      "style.flipV",
    ],
    baseProps: shapeBase,
    create: (props) => shape(props as never),
    wrap: (target, index) => canvas(target, index, "shape"),
  }),
  createNodeSpec({
    id: "shape-flex-child",
    declaration: "shape",
    capability: "box",
    declarationRoot: declarationRoot("shape"),
    slotPaths: [
      "style.flexGrow",
      "style.flexShrink",
      "style.flexBasis",
      "style.alignSelf",
      "style.opacity",
    ],
    baseProps: {
      id: "shape",
      style: {
        width: 120,
        height: 80,
        background: "#2563EB",
      },
    },
    create: (props) => shape(props as never),
    wrap: (target, index) => flexHost(target, index, "shape-flex-child"),
  }),
  createNodeSpec({
    id: "shape-grid-child",
    declaration: "shape",
    capability: "box",
    declarationRoot: declarationRoot("shape"),
    slotPaths: [
      "style.gridColumn",
      "style.gridRow",
      "style.justifySelf",
      "style.alignSelf",
    ],
    baseProps: {
      id: "shape",
      style: {
        width: 120,
        height: 80,
        background: "#2563EB",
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
    declarationRoot: declarationRoot("box"),
    slotPaths: [
      "style.display",
      "style.background",
      "style.border.style",
      "style.align",
      "style.fontStyle",
      "style.textDecoration",
      "style.textTransform",
      "style.textWrap",
      "style.verticalAlign",
    ],
    baseProps: {
      id: "box",
      style: {
        display: "block",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props) =>
      box(props as never).append(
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
    declarationRoot: declarationRoot("box"),
    slotPaths: [
      "style.flexDirection",
      "style.flexWrap",
      "style.justifyContent",
      "style.alignItems",
      "style.alignContent",
      "style.background",
      "style.border.style",
    ],
    baseProps: {
      id: "box",
      style: {
        display: "flex",
        flexDirection: "row",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props, index) =>
      box(props as never).append(
        shape({
          id: `flex-child-a-${index}`,
          style: { width: 60, height: 40, background: "#2563EB" },
        }),
        shape({
          id: `flex-child-b-${index}`,
          style: { width: 60, height: 40, background: "#059669" },
        }),
      ),
    wrap: (target, index) => canvas(target, index, "box-flex"),
  }),
  createNodeSpec({
    id: "box-grid",
    declaration: "box",
    capability: "box",
    declarationRoot: declarationRoot("box"),
    slotPaths: [
      "style.justifyItems",
      "style.alignItems",
      "style.gridAutoRows",
      "style.rowGap",
      "style.columnGap",
      "style.background",
      "style.border.style",
    ],
    explicitSlots: [{ path: "style.gridAutoRows", values: ["80px", "1fr"] }],
    baseProps: {
      id: "box",
      style: {
        display: "grid",
        gridTemplateColumns: "140px 140px",
        gridTemplateRows: "80px 80px",
        ...canvasStyle,
        background: "#EFF6FF",
        border: { color: "#0F172A", width: 1, style: "solid" },
      },
    },
    create: (props, index) =>
      box(props as never).append(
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
 * Narrow line-port spec used by the certifier counterexample test. Two slots make every pair
 * appear exactly once, so deleting one case removes exactly one observable tuple.
 */
export function buildLinePortCounterexampleSpec(): GenerationSpec {
  return createNodeSpec({
    id: "line-ports",
    declaration: "line",
    capability: "line",
    declarationRoot: declarationRoot("line"),
    slotPaths: ["from.port", "to.port"],
    baseProps: lineBaseProps,
    create: (props) => line(props as never),
    wrap: (target, index) => lineCaseSlide(target, index, "line-ports"),
  });
}

const mediaSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "line",
    declaration: "line",
    capability: "line",
    declarationRoot: declarationRoot("line"),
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
    create: (props) => line(props as never),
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
    declarationRoot: declarationRoot("image"),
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
    declarationRoot: declarationRoot("video"),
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
    declarationRoot: declarationRoot("audio"),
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
    declarationRoot: declarationRoot("table"),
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
    declarationRoot: declarationRoot("row"),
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
    declarationRoot: declarationRoot("cell"),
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
];

const textSpecs: readonly GenerationSpec[] = [
  createNodeSpec({
    id: "text",
    declaration: "text",
    capability: "text",
    declarationRoot: declarationRoot("text"),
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
    declarationRoot: declarationRoot("paragraph"),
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
      declarationRoot: declarationRoot(id),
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
        if (factory === "slideNumber") return slideNumber(props as never);
        return dateTime(props as never);
      },
      wrap: (target, index) => [richTextSlide(target, index, id)],
    }),
  ),
  createNodeSpec({
    id: "notes",
    declaration: "notes",
    capability: "notes",
    declarationRoot: declarationRoot("notes"),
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
    declarationRoot: declarationRoot("comment"),
    slotPaths: ["position.x"],
    explicitSlots: [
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
    declarationRoot: declarationRoot("group"),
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
    declarationRoot: declarationRoot("slide"),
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
    declarationRoot: declarationRoot("slide"),
    slotPaths: ["transition.duration"],
    explicitSlots: [{ path: "transition.kind", values: ["fade"] }],
    baseProps: { id: "slide", transition: transitions.fade({ duration: 500 }) },
    create: (props) => slide(props as never),
    wrap: (target) => [target],
  }),
  createNodeSpec({
    id: "slide-transition-strips",
    declaration: "slide",
    capability: "transition",
    declarationRoot: declarationRoot("slide"),
    slotPaths: ["transition.direction", "transition.duration"],
    explicitSlots: [
      { path: "transition.kind", values: ["strips"] },
      {
        path: "transition.direction",
        values: ["leftUp", "rightUp", "leftDown", "rightDown"],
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
    declarationRoot: declarationRoot("slide"),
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
    declarationRoot: declarationRoot("slide"),
    slotPaths: ["transition.direction", "transition.duration"],
    explicitSlots: [
      { path: "transition.kind", values: ["flip"] },
      { path: "transition.direction", values: ["left", "right"] },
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
    declarationRoot: declarationRoot("slide"),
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
  const slots = coverageSlotsForPaths(
    declarationRoot(options.declaration),
    isLayout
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
          "headerFooter.dateTime",
          "headerFooter.footer",
          "headerFooter.header",
          "headerFooter.slideNumber",
          "colorMap.accent1",
          "colorMap.bg1",
          "style.align",
          "style.fontStyle",
          "background",
        ],
  );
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
    model: buildCoverageModel(slots),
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

const structureSpecs: readonly GenerationSpec[] = (() => {
  const placeholderSlots = coverageSlotsForPaths(
    declarationRoot("placeholder"),
    ["style.background", "style.border.style", "style.opacity"],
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
    model: buildCoverageModel(placeholderSlots),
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
      }).append(placeholder(props as never));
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

  const sectionPropsFor = (
    assignments: ReadonlyMap<string, unknown>,
  ): Record<string, unknown> =>
    applyAssignments({ name: "Opening" }, assignments);
  const sectionSpec: GenerationSpec = {
    id: "section",
    declaration: "section",
    capability: "notes",
    model: buildCoverageModel([
      {
        path: "name",
        values: ["Opening", "Приложение"],
      },
    ]),
    slots: [{ path: "name", values: ["Opening", "Приложение"] }],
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

  const deckSlots = coverageSlotsForPaths(declarationRoot("deck"), [
    "notesHeaderFooter.dateTime.format",
    "notesHeaderFooter.pageNumber",
    "handoutHeaderFooter.dateTime.format",
    "handoutHeaderFooter.pageNumber",
    "style.align",
    "style.fontStyle",
    "style.textDecoration",
    "style.textTransform",
    "style.textWrap",
    "style.verticalAlign",
  ]);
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
    model: buildCoverageModel(deckSlots),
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

  const motionScopeSlots = coverageSlotsForPaths(
    declarationRoot("motion-scope"),
    ["mode", "delay", "each"],
  );
  const motionScopePropsFor = (
    assignments: ReadonlyMap<string, unknown>,
  ): Record<string, unknown> =>
    applyAssignments({ mode: "stagger", delay: 0, each: 100 }, assignments);
  const motionScopeSpec: GenerationSpec = {
    id: "motion-scope",
    declaration: "motion-scope",
    capability: "motion",
    model: buildCoverageModel(motionScopeSlots),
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
    declarationRoot: declarationRoot("motion-step"),
    slotPaths: ["n"],
    explicitSlots: [{ path: "n", values: [1, 3] }],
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
  const probe = (
    specId: string,
    path: string,
    candidates: readonly unknown[],
  ): PerturbationProbeDefinition => {
    const spec = specs.get(specId);
    if (spec === undefined) {
      throw new Error(`Unknown perturbation spec ${JSON.stringify(specId)}.`);
    }
    return {
      id: `${specId}:${path}`,
      declaration: spec.declaration,
      path,
      candidates,
      base: () => spec.build(new Map(), 0),
      perturb: (value) => spec.build(new Map([[path, value]]), 0),
    };
  };

  return Object.freeze([
    // Container display modes and the cross-mode rejection matrix.
    probe("box-block", "style.display", ["flex", "grid"]),
    probe("box-block", "style.padding", [8]),
    probe("box-block", "style.flexDirection", ["column"]),
    probe("box-block", "style.gridTemplateColumns", ["120px 120px"]),
    probe("box-block", "style.gap", [8]),
    probe("box-flex", "style.flexDirection", ["column"]),
    probe("box-flex", "style.justifyContent", ["center", "space-between"]),
    probe("box-flex", "style.alignItems", ["center"]),
    probe("box-flex", "style.gap", [12]),
    probe("box-flex", "style.gridTemplateColumns", ["120px 120px"]),
    probe("box-grid", "style.gridTemplateColumns", ["120px 1fr"]),
    probe("box-grid", "style.gridTemplateRows", ["90px 90px"]),
    probe("box-grid", "style.justifyItems", ["center"]),
    probe("box-grid", "style.rowGap", [8]),
    probe("box-grid", "style.flexDirection", ["column"]),
    probe("shape-flex-child", "style.flexGrow", [1]),
    probe("shape-flex-child", "style.flexBasis", [80]),
    probe("shape-flex-child", "style.alignSelf", ["center"]),
    probe("shape-grid-child", "style.gridColumn", [2]),
    probe("shape-grid-child", "style.justifySelf", ["center"]),
    probe("shape", "style.flexGrow", [1]),

    // Canvas primitives.
    probe("shape", "geometry", ["ellipse", "roundRect"]),
    probe("shape", "style.opacity", [0.4]),
    probe("shape", "style.background", ["#059669", "accent2"]),
    probe("shape", "style.border.style", ["dashed"]),
    probe("shape", "style.rotate", [15]),
    probe("shape", "style.flipH", [true]),
    probe("shape", "style.borderRadius", [12]),
    probe("line", "routing", ["curved", "elbow"]),
    probe("line", "from.port", ["left", "top"]),
    probe("line", "to.port", ["bottom", "right"]),
    probe("line", "stroke.style", ["dashed"]),
    probe("line", "stroke.width", [3]),
    probe("line", "stroke.color", ["#2563EB", "accent2"]),
    probe("line", "stroke.startArrow", ["arrow"]),
    probe("image", "fit", ["cover", "fill"]),
    probe("image", "crop.left", [0.25]),
    probe("image", "alt", ["替代文本"]),
    probe("image", "style.opacity", [0.6]),
    probe("video", "fit", ["cover"]),
    probe("video", "loop", [true]),
    probe("video", "muted", [true]),
    probe("video", "autoPlay", [true]),
    probe("video", "volume", [0.5]),
    probe("audio", "autoPlay", [true]),
    probe("audio", "loop", [true]),
    probe("audio", "muted", [true]),
    probe("audio", "hideDuringShow", [true]),
    probe("audio", "volume", [0.5]),

    // Table structure.
    probe("table", "style.align", ["center"]),
    probe("table", "style.fontStyle", ["italic"]),
    probe("table", "style.background", ["#EFF6FF"]),
    probe("row", "style.align", ["center"]),
    probe("row", "style.background", ["#EFF6FF"]),
    probe("row", "style.border.style", ["dashed"]),
    probe("cell", "style.align", ["center"]),
    probe("cell", "style.verticalAlign", ["top", "bottom"]),
    probe("cell", "style.background", ["#EFF6FF"]),
    probe("cell", "style.border.style", ["dashed"]),

    // Chart variants.
    probe("chart-column-bar", "legend.position", ["bottom"]),
    probe("chart-column-bar", "displayBlanksAs", ["span"]),
    probe("chart-column-bar", "style.fontStyle", ["italic"]),
    probe("chart-column-bar", "groups[0].kind", ["bar"]),
    probe("chart-line-area", "groups[0].kind", ["area"]),
    probe("chart-line-area", "legend.position", ["top"]),
    probe("chart-pie-doughnut", "groups[0].kind", ["doughnut"]),
    probe("chart-pie-doughnut", "legend.position", ["bottom"]),
    probe("chart-scatter", "style.fontStyle", ["italic"]),
    probe("chart-bubble", "style.fontStyle", ["italic"]),
    probe("chart-radar", "style.fontStyle", ["italic"]),
    probe("chart-stock", "style.fontStyle", ["italic"]),

    // Rich text.
    probe("text", "style.align", ["center"]),
    probe("text", "style.color", ["#059669"]),
    probe("text", "style.fontStyle", ["italic"]),
    probe("text", "style.fontWeight", ["bold"]),
    probe("text", "style.textDecoration", ["underline"]),
    probe("text", "style.textTransform", ["uppercase"]),
    probe("text", "style.textWrap", ["nowrap"]),
    probe("text", "style.verticalAlign", ["bottom"]),
    probe("paragraph", "style.align", ["center"]),
    probe("paragraph", "style.color", ["#059669"]),
    probe("paragraph", "style.fontStyle", ["italic"]),
    probe("span", "style.color", ["#059669"]),
    probe("span", "style.fontStyle", ["italic"]),
    probe("span", "style.textDecoration", ["underline"]),
    probe("sup", "style.color", ["#059669"]),
    probe("sub", "style.color", ["#059669"]),
    probe("slide-number", "style.color", ["#059669"]),
    probe("date-time", "format", ["datetime5", "datetimeFigureOut"]),
    probe("date-time", "style.color", ["#059669"]),
    probe("notes", "style.align", ["center"]),
    probe("notes", "style.fontStyle", ["italic"]),

    // Annotations and grouping.
    probe("comment", "author", ["Émile Zola"]),
    probe("comment", "initials", ["EZ"]),
    probe("comment", "position.x", [48]),
    probe("group", "style.align", ["center"]),
    probe("group", "style.color", ["#059669"]),
    probe("group", "style.fontStyle", ["italic"]),

    // Page, master, layout, placeholder, and deck declarations.
    probe("slide", "hidden", [true]),
    probe("slide", "showMasterShapes", [false]),
    probe("slide", "background", ["#059669", "accent2"]),
    probe("slide", "advanceAfter", [2500]),
    probe("slide", "transition", [transitions.fade({ duration: 400 })]),
    probe("slide-master", "preserve", [false]),
    probe("slide-master", "headerFooter.footer", [true]),
    probe("slide-master", "colorMap.accent1", ["accent2"]),
    probe("slide-master", "style.fontStyle", ["italic"]),
    probe("slide-master", "background", ["#059669"]),
    probe("slide-master", "transition", [transitions.fade({ duration: 400 })]),
    probe("slide-layout", "type", ["title"]),
    probe("slide-layout", "preserve", [false]),
    probe("slide-layout", "showMasterShapes", [false]),
    probe("slide-layout", "colorMapOverride.accent1", ["accent2"]),
    probe("slide-layout", "style.fontStyle", ["italic"]),
    probe("slide-layout", "transition", [transitions.fade({ duration: 400 })]),
    probe("placeholder", "style.background", ["#EFF6FF"]),
    probe("placeholder", "style.opacity", [0.6]),
    probe("placeholder", "style.border.style", ["dashed"]),
    probe("deck", "width", [1024]),
    probe("deck", "height", [540]),
    probe("deck", "title", ["Perturbed deck"]),
    probe("deck", "style.align", ["center"]),
    probe("deck", "notesHeaderFooter.dateTime.format", ["datetime5"]),
    probe("deck", "notesHeaderFooter.pageNumber", [false]),
    probe("section", "name", ["Appendix"]),
    probe("motion-scope", "mode", ["parallel", "stagger"]),
    probe("motion-scope", "delay", [50]),
    probe("motion-scope", "each", [200]),
    probe("motion-step", "n", [3]),
  ]);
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
