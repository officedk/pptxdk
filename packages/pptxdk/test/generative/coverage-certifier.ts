/**
 * Independent post-run coverage certifier (`U \ (O ∪ R) = ∅`).
 *
 * This module deliberately never imports `ipog.ts`, `base-templates.ts`, `boundary-values.ts`,
 * or `oracle-runner.ts`. It reads the public type surface extracted by the compiler, checks that
 * every public component declaration and every public `*Options` bag is accounted for (with only
 * machine-verified opaque-handle exemptions), derives full discrete slot domains without trimming
 * values, enumerates every theoretical `t`-way tuple in `U`, collects `O` strictly from each
 * verified deck's unique target authoring `id` node, independently calls public `resolve` (or the
 * owning public option entry point) on minimal documents to audit every rejection certificate in
 * `R`, and fails if any tuple or public property is missing.
 */
import {
  BuildError,
  CapabilityError,
  CodegenError,
  CommonNode,
  appear,
  codegen,
  fade,
  font,
  path as customPath,
  preview,
  resolve,
  spin,
  type BuildDiagnostic,
} from "@officedk/pptxdk";
import { previewPng, resolve as nodeResolve } from "@officedk/pptxdk/node";
import { preview as previewEntry } from "@officedk/pptxdk/preview";
import {
  audio,
  box,
  cell,
  chart,
  comment,
  createMotionScopeHandle,
  dateTime,
  deck,
  defineSlideLayout,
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
  type DeckAuthorProps,
} from "@officedk/pptxdk/vanilla";

import type {
  OpaqueHandleKind,
  PublicModuleName,
  PublicObjectNode,
  PublicTypeNode,
  PublicTypeSurface,
} from "../public-type-extractor/extract-public-types.ts";
import { walkDocumentNodes } from "../public-type-extractor/walk-document-nodes.ts";

/** One exact property value of a minimal isolated rejection case. */
export type VariedSlot = {
  readonly path: string;
  readonly value: unknown;
};

/** Canonical layout roles used to partition layout-mode properties cleanly across contexts. */
export type LayoutContext =
  | "canvas"
  | "block"
  | "flex-container"
  | "grid-container"
  | "flex-item"
  | "grid-item";

export type VariantDiscriminator = {
  /** Property path of the union node, relative to the declaration props. */
  readonly path: string;
  /** Literal value of the union's discriminant (`kind`, `type`, etc.). */
  readonly value: string;
  /** Optional explicit discriminant field name when a mixed union has no compiler discriminantKey. */
  readonly key?: string;
};

export type SlotDomain = {
  readonly path: string;
  readonly values: readonly unknown[];
};

export type CoverageTarget = {
  readonly specId: string;
  readonly declaration: string;
  /**
   * Optional structural subtree root relative to the declaration props (e.g. `"transition"`,
   * `"footerPlaceholders.footer"`, `"placeholders.slot"`). Omitted means the whole declaration.
   */
  readonly rootPath?: string;
  /** Optional multiple structural subtree roots (e.g. `["enter", "emphasis", "exit"]`). */
  readonly rootPaths?: readonly string[];
  readonly layoutContext?: LayoutContext;
  readonly variantDiscriminator?: VariantDiscriminator;
  readonly variantDiscriminators?: readonly VariantDiscriminator[];
  /** Optional object fields whose absent/present state is a boolean coverage axis. */
  readonly presencePaths?: readonly string[];
  /**
   * Additional axes for continuous scalars or chart structures not recoverable from flattened
   * intersections. Still audited in full against `O ∪ R`.
   */
  readonly extraSlots?: readonly SlotDomain[];
};

/** One extracted public `*Options` bag target. */
export type OptionCoverageTarget = {
  readonly specId: string;
  readonly module: PublicModuleName;
  readonly typeName: string;
  readonly extraSlots?: readonly SlotDomain[];
};

/** Observed public option-bag call arguments recorded after a passing public API invocation. */
export type OptionValueObservation = {
  readonly specId: string;
  readonly values: Readonly<Record<string, unknown>>;
};

/**
 * Explicit machine-checked exemption for a property whose runtime value is an opaque SDK handle
 * or host callback (e.g. `AbortSignal`, `FontProvider`, `Theme`, `MorphKey`, `Uint8Array`).
 * Every entry is validated against the real compiler type surface.
 */
export type OpaquePropertyExemption = {
  /** `"decl:<kind>"` or `"opt:<module>:<typeName>"`. */
  readonly owner: string;
  /** Normalized path using `[]` for arrays and `.*` for record maps. */
  readonly path: string;
  readonly handle: OpaqueHandleKind;
  readonly reason: string;
};

export type CertifierVerifiedDeck = {
  readonly specId: string;
  /** Unique authoring `id`s of the target nodes certified by this batch document. */
  readonly targetIds: readonly string[];
  readonly document: CommonNode;
};

export type CertifierRejection = {
  readonly specId: string;
  readonly declaration: string;
  readonly isolatedCaseCount: number;
  readonly diagnostics: readonly BuildDiagnostic[];
  readonly variedSlots: readonly VariedSlot[];
  readonly layoutContext?: LayoutContext;
  /**
   * Optional minimal legal baseline props for variant targets (e.g. a specific chart group or
   * transition kind). The certifier independently verifies that this baseline PASSES public
   * `resolve` BEFORE applying `variedSlots`, so an invalid baseline can never disguise a forgery.
   */
  readonly contextProps?: Readonly<Record<string, unknown>>;
};

export type OptionRejection = {
  readonly specId: string;
  readonly module: PublicModuleName;
  readonly typeName: string;
  readonly isolatedCaseCount: number;
  readonly diagnostics: readonly BuildDiagnostic[];
  readonly variedSlots: readonly VariedSlot[];
};

export type CertifierInput = {
  readonly surface: PublicTypeSurface;
  readonly targets: readonly CoverageTarget[];
  readonly optionTargets?: readonly OptionCoverageTarget[];
  readonly opaqueExemptions?: readonly OpaquePropertyExemption[];
  readonly verifiedDecks: readonly CertifierVerifiedDeck[];
  readonly optionObservations?: readonly OptionValueObservation[];
  readonly confirmedRejections: readonly CertifierRejection[];
  readonly confirmedOptionRejections?: readonly OptionRejection[];
  /**
   * Optional verifier callback for PPTX-producing `*Options` bags (`EmitOptions`, `BuildOptions`,
   * `NodeBuildOptions`, `BuildFromSourceOptions`), routed through the single sanctioned PPTX exit
   * in `oracle-runner.ts` so the certifier itself never produces PPTX bytes.
   */
  readonly verifyEmitOption?: (
    optionKey: string,
    optionBag: Readonly<Record<string, unknown>>,
  ) => Promise<void>;
  readonly strength: number;
};

export type SpecCoverage = {
  readonly specId: string;
  readonly theoretical: number;
  readonly observed: number;
  readonly rejected: number;
  readonly missing: number;
};

export type CoverageCertificate = {
  readonly specs: readonly SpecCoverage[];
  readonly optionSpecs: readonly SpecCoverage[];
  readonly theoretical: number;
  readonly observed: number;
  readonly rejected: number;
};

export class CoverageCertificationError extends Error {
  readonly missing: readonly string[];
  readonly coverage: CoverageCertificate;

  constructor(coverage: CoverageCertificate, missing: readonly string[]) {
    super(
      `Coverage certification failed: ${missing.length} issue(s) across ${coverage.theoretical} theoretical tuples.\n${missing
        .slice(0, 30)
        .join("\n")}`,
    );
    this.name = "CoverageCertificationError";
    this.missing = missing;
    this.coverage = coverage;
  }
}

export class InvalidRejectionCertificateError extends Error {
  readonly rejection: CertifierRejection | OptionRejection;

  constructor(rejection: CertifierRejection | OptionRejection, reason: string) {
    super(
      `Invalid rejection certificate for ${rejection.specId}: ${reason} (isolatedCaseCount=${rejection.isolatedCaseCount}, diagnostics=${rejection.diagnostics.length}, variedSlots=${rejection.variedSlots.length})`,
    );
    this.name = "InvalidRejectionCertificateError";
    this.rejection = rejection;
  }
}

const MAX_SCOPE_DEPTH = 4;

/** Discrete layout properties owned by the public `LayoutStyle` shape. */
const layoutPropertyNames: ReadonlySet<string> = new Set([
  "alignContent",
  "alignItems",
  "alignSelf",
  "display",
  "flexDirection",
  "flexWrap",
  "gridColumn",
  "gridRow",
  "justifyContent",
  "justifyItems",
  "justifySelf",
  "position",
]);

const layoutContextProperties: Readonly<
  Record<LayoutContext, ReadonlySet<string>>
> = {
  canvas: new Set(),
  block: new Set(["display", "position"]),
  "flex-container": new Set([
    "display",
    "position",
    "flexDirection",
    "flexWrap",
    "justifyContent",
    "alignItems",
    "alignContent",
  ]),
  "grid-container": new Set([
    "display",
    "position",
    "alignItems",
    "alignContent",
    "justifyItems",
  ]),
  "flex-item": new Set(["position", "alignSelf"]),
  "grid-item": new Set(["position", "justifySelf", "alignSelf"]),
};

function emptyCertificate(): CoverageCertificate {
  return {
    specs: [],
    optionSpecs: [],
    theoretical: 0,
    observed: 0,
    rejected: 0,
  };
}

function canonical(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

function uniqueValues(values: readonly unknown[]): readonly unknown[] {
  const byKey = new Map<string, unknown>();
  for (const value of values) {
    if (!byKey.has(canonical(value))) byKey.set(canonical(value), value);
  }
  return [...byKey.entries()]
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([, value]) => value);
}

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

function flattenUnionMembers(node: PublicTypeNode): readonly PublicTypeNode[] {
  if (node.kind !== "union") return [node];
  return node.members.flatMap((member) => flattenUnionMembers(member));
}

function childNodes(
  node: PublicTypeNode,
  segment: PathSegment,
): readonly PublicTypeNode[] {
  switch (node.kind) {
    case "object": {
      const field = node.properties.find(
        (property) => property.name === segment.key,
      );
      if (field !== undefined) return [field.type];
      if (node.indexValue !== undefined) return [node.indexValue];
      return [];
    }
    case "array":
      return segment.arrayIndex && /^\d+$/u.test(segment.key)
        ? [node.element]
        : [];
    case "union":
      return node.members.flatMap((member) => childNodes(member, segment));
    case "literal":
    case "scalar":
    case "null":
    case "never":
    case "opaque":
    case "tuple":
    case "cycle":
      return [];
  }
  return [];
}

function resolveDeclarationPath(
  root: PublicTypeNode,
  path: string,
): readonly PublicTypeNode[] {
  let nodes: readonly PublicTypeNode[] = [root];
  for (const segment of parsePath(path)) {
    nodes = nodes.flatMap((node) => childNodes(node, segment));
  }
  return nodes;
}

function declarationProps(
  surface: PublicTypeSurface,
  declaration: string,
): PublicObjectNode {
  const spec = surface.declarations.find((item) => item.kind === declaration);
  const props = spec?.vanilla?.props ?? spec?.react?.props;
  if (props === undefined) {
    throw new CoverageCertificationError(emptyCertificate(), [
      `No public declaration props for ${JSON.stringify(declaration)}.`,
    ]);
  }
  return props;
}

function hasAuthoringIdProp(
  surface: PublicTypeSurface,
  declaration: string,
): boolean {
  const props = declarationProps(surface, declaration);
  return props.properties.some((property) => property.name === "id");
}

function objectBranches(node: PublicTypeNode): readonly PublicObjectNode[] {
  return flattenUnionMembers(node).filter(
    (member): member is PublicObjectNode => member.kind === "object",
  );
}

/** Narrows an explicitly requested scope root to its single object branch when needed. */
function scopeRoot(node: PublicTypeNode): PublicTypeNode {
  if (node.kind !== "union") return node;
  if (node.discriminantKey !== undefined) return node;
  const objects = objectBranches(node);
  if (objects.length === 1) return objects[0]!;
  return node;
}

function isBooleanScalar(node: PublicTypeNode): boolean {
  return node.kind === "scalar" && node.scalar === "boolean";
}

function isContinuousScalar(node: PublicTypeNode): boolean {
  return node.kind === "scalar" && node.scalar !== "boolean";
}

type DeriveState = {
  readonly declaration?: string;
  readonly slots: Map<string, unknown[]>;
  readonly presencePaths: ReadonlySet<string>;
  readonly layoutContext: LayoutContext | undefined;
  readonly variants: readonly VariantDiscriminator[];
};

function addSlot(
  state: DeriveState,
  path: string,
  values: readonly unknown[],
): void {
  if (path === "" || values.length === 0) return;
  const existing = state.slots.get(path);
  if (existing === undefined) {
    state.slots.set(path, [...values]);
    return;
  }
  const merged = uniqueValues([...existing, ...values]);
  state.slots.set(path, [...merged]);
}

function shouldSkipLayoutProperty(
  state: DeriveState,
  objectPath: string,
  propertyName: string,
): boolean {
  if (!layoutPropertyNames.has(propertyName)) return false;
  if (state.layoutContext === undefined) return false;
  if (objectPath !== "style" && !objectPath.endsWith(".style")) return false;
  return !layoutContextProperties[state.layoutContext].has(propertyName);
}

function branchHasDiscreteLeaves(
  node: PublicObjectNode,
  depth: number,
  state: DeriveState,
): boolean {
  const probe: DeriveState = {
    ...(state.declaration === undefined
      ? {}
      : { declaration: state.declaration }),
    slots: new Map(),
    presencePaths: state.presencePaths,
    layoutContext: state.layoutContext,
    variants: state.variants,
  };
  visitNode(node, "__probe__", depth, probe);
  return probe.slots.size > 0;
}

function visitNode(
  node: PublicTypeNode,
  path: string,
  depth: number,
  state: DeriveState,
): void {
  if (depth > MAX_SCOPE_DEPTH) return;
  switch (node.kind) {
    case "literal":
      addSlot(state, path, [node.value]);
      return;
    case "scalar":
      if (node.scalar === "boolean") addSlot(state, path, [false, true]);
      return;
    case "null":
    case "never":
    case "opaque":
    case "cycle":
    case "tuple":
      return;
    case "array":
      visitNode(node.element, `${path}[0]`, depth + 1, state);
      return;
    case "object": {
      if (node.properties.length === 0 && node.indexValue !== undefined) {
        if (state.declaration === "slide" && path === "placeholders") return;
        const mapKey = path === "legend.entries" ? "0" : "slot";
        visitNode(node.indexValue, `${path}.${mapKey}`, depth + 1, state);
        return;
      }
      // Record-like objects with numeric level keys (such as `textStyles` 1..9) repeat the exact
      // same field shape at every level; visiting the first level keeps the space finite without
      // dropping any property family.
      const numericKeys = node.properties
        .map((property) => property.name)
        .filter((name) => /^\d+$/u.test(name));
      const fields =
        numericKeys.length === node.properties.length &&
        node.properties.length > 0
          ? [node.properties[0]!]
          : node.properties;
      for (const field of fields) {
        if (field.name === "children" || field.name === "key") continue;
        if (shouldSkipLayoutProperty(state, path, field.name)) continue;
        const childPath = path === "" ? field.name : `${path}.${field.name}`;
        if (state.presencePaths.has(childPath)) continue;
        visitNode(field.type, childPath, depth + 1, state);
      }
      return;
    }
    case "union": {
      const matchedVariant = state.variants.find(
        (variant) => variant.path === path,
      );
      if (matchedVariant !== undefined) {
        const discKey = matchedVariant.key ?? node.discriminantKey;
        if (discKey !== undefined) {
          const branch = objectBranches(node).find((member) => {
            const field = member.properties.find(
              (property) => property.name === discKey,
            );
            return (
              field !== undefined &&
              field.type.kind === "literal" &&
              field.type.value === matchedVariant.value
            );
          });
          if (branch !== undefined) {
            visitNode(branch, path, depth, state);
            return;
          }
        }
      }
      if (node.discriminantKey !== undefined) {
        const values = objectBranches(node).map((branch) => {
          const field = branch.properties.find(
            (property) => property.name === node.discriminantKey,
          );
          return field?.type.kind === "literal" ? field.type.value : undefined;
        });
        const literals = uniqueValues(
          values.filter(
            (value): value is string | number | boolean => value !== undefined,
          ),
        );
        if (literals.length > 0) {
          addSlot(
            state,
            path === ""
              ? node.discriminantKey
              : `${path}.${node.discriminantKey}`,
            literals,
          );
        }
        return;
      }

      const flat = flattenUnionMembers(node);
      const objects = flat.filter(
        (member): member is PublicObjectNode => member.kind === "object",
      );
      const literals = uniqueValues(
        flat
          .filter(
            (member): member is Extract<PublicTypeNode, { kind: "literal" }> =>
              member.kind === "literal",
          )
          .map((member) => member.value),
      );
      const hasBoolean = flat.some(isBooleanScalar);
      const hasContinuous = flat.some(isContinuousScalar);
      const hasOtherStructural = flat.some(
        (member) =>
          member.kind === "array" ||
          member.kind === "tuple" ||
          member.kind === "opaque" ||
          member.kind === "cycle",
      );

      if (objects.length === 0) {
        if (literals.length > 0) {
          // A lone literal next to continuous scalars (`"auto" | number`) is a continuous-domain
          // sentinel exercised by boundary probes rather than a multi-value discrete enum.
          if (literals.length === 1 && hasContinuous && !hasBoolean) return;
          addSlot(
            state,
            path,
            hasBoolean ? uniqueValues([...literals, false, true]) : literals,
          );
        } else if (hasBoolean) {
          addSlot(state, path, [false, true]);
        }
        return;
      }

      // A sealed Font descriptor created by `font(...)` is not a plain authored object literal;
      // its own options live on `root:FontOptions`. Keep theme font literals when present.
      if (objects.length === 1 && objects[0]!.aliasName === "Font") {
        if (literals.length >= 2) addSlot(state, path, literals);
        return;
      }

      if (objects.length === 1 && !hasOtherStructural) {
        const onlyWrapperAroundObject = flat.every(
          (member) =>
            member.kind === "object" ||
            member.kind === "literal" ||
            member.kind === "null" ||
            member.kind === "never" ||
            member.kind === "scalar",
        );
        if (onlyWrapperAroundObject) {
          visitNode(objects[0]!, path, depth, state);
          return;
        }
      }

      if (objects.length > 1 && !hasOtherStructural && literals.length < 2) {
        const propertySets = objects.map(
          (object) =>
            new Set(object.properties.map((property) => property.name)),
        );
        const hasSuperset = propertySets.some((candidate) =>
          propertySets.every((set) =>
            [...set].every((name) => candidate.has(name)),
          ),
        );
        if (hasSuperset) {
          for (const object of objects) visitNode(object, path, depth, state);
          return;
        }
        // When a non-discriminated object union has exactly one branch with discrete leaves (such
        // as `line.from`: `{ id, port } | { x, y }`), visit that discrete branch so its enum does
        // not vanish from `U`.
        const discreteBranches = objects.filter((object) =>
          branchHasDiscreteLeaves(object, depth, state),
        );
        if (discreteBranches.length === 1) {
          visitNode(discreteBranches[0]!, path, depth, state);
          return;
        }
      }

      if (literals.length >= 2) addSlot(state, path, literals);
      return;
    }
  }
}

function isObjectNode(node: PublicTypeNode): boolean {
  return node.kind === "object" || objectBranches(node).length > 0;
}

function targetVariants(
  target: CoverageTarget,
): readonly VariantDiscriminator[] {
  const list: VariantDiscriminator[] = [];
  if (target.variantDiscriminator !== undefined) {
    list.push(target.variantDiscriminator);
  }
  if (target.variantDiscriminators !== undefined) {
    list.push(...target.variantDiscriminators);
  }
  return list;
}

/**
 * Derives every discrete slot and its COMPLETE discrete value domain for one coverage target
 * directly from the compiler-extracted public type surface (no value-domain trimming).
 */
export function deriveCoverageSlots(
  surface: PublicTypeSurface,
  target: CoverageTarget,
): readonly SlotDomain[] {
  const props = declarationProps(surface, target.declaration);
  const state: DeriveState = {
    declaration: target.declaration,
    slots: new Map(),
    presencePaths: new Set(target.presencePaths ?? []),
    layoutContext: target.layoutContext,
    variants: targetVariants(target),
  };
  for (const presencePath of target.presencePaths ?? []) {
    const nodes = resolveDeclarationPath(props, presencePath);
    if (nodes.length === 0 || !nodes.some(isObjectNode)) {
      throw new CoverageCertificationError(emptyCertificate(), [
        `Presence path ${JSON.stringify(presencePath)} does not resolve to an object on declaration ${JSON.stringify(target.declaration)} (${target.specId}).`,
      ]);
    }
    addSlot(state, presencePath, [false, true]);
  }
  for (const slot of target.extraSlots ?? []) {
    addSlot(state, slot.path, slot.values);
  }
  const roots = target.rootPaths ?? [target.rootPath ?? ""];
  for (const scope of roots) {
    const nodes = resolveDeclarationPath(props, scope);
    if (nodes.length === 0) {
      throw new CoverageCertificationError(emptyCertificate(), [
        `Coverage root ${JSON.stringify(scope)} does not exist on declaration ${JSON.stringify(target.declaration)} (${target.specId}).`,
      ]);
    }
    for (const node of nodes) {
      const rootNode = state.variants.some((variant) => variant.path === scope)
        ? node
        : scopeRoot(node);
      visitNode(rootNode, scope, 0, state);
    }
  }
  return [...state.slots.entries()]
    .map(([path, values]) => ({ path, values: uniqueValues(values) }))
    .sort((left, right) => left.path.localeCompare(right.path));
}

function optionNode(
  surface: PublicTypeSurface,
  target: OptionCoverageTarget,
): PublicTypeNode {
  const option = surface.options.find(
    (item) =>
      item.module === target.module && item.typeName === target.typeName,
  );
  if (option === undefined) {
    throw new CoverageCertificationError(emptyCertificate(), [
      `No public option type ${target.module}:${target.typeName} exists on the extracted surface.`,
    ]);
  }
  return option.type;
}

/** Derives every discrete option-bag slot and its COMPLETE value domain from the public types. */
export function deriveOptionSlots(
  surface: PublicTypeSurface,
  target: OptionCoverageTarget,
): readonly SlotDomain[] {
  const state: DeriveState = {
    slots: new Map(),
    presencePaths: new Set(),
    layoutContext: undefined,
    variants: [],
  };
  for (const slot of target.extraSlots ?? []) {
    addSlot(state, slot.path, slot.values);
  }
  visitNode(optionNode(surface, target), "", 0, state);
  return [...state.slots.entries()]
    .map(([path, values]) => ({ path, values: uniqueValues(values) }))
    .sort((left, right) => left.path.localeCompare(right.path));
}

// ---------------------------------------------------------------------------
// Surface completeness & machine-checked opaque-handle exemptions
// ---------------------------------------------------------------------------

function normalizeCoveragePath(path: string): string {
  return path
    .replaceAll(/\[\d+\]/gu, "[]")
    .replaceAll(/\.slot(?=\.|$)/gu, ".*")
    .replaceAll(/\.\d+(?=\.|$)/gu, ".*");
}

function isLayoutSlotPath(path: string): boolean {
  const match = /(?:^|\.)style\.([^.]+)$/u.exec(path);
  return match !== null && layoutPropertyNames.has(match[1]!);
}

function collectOpaqueHandles(
  node: PublicTypeNode,
  path: string,
  depth: number,
  out: Map<string, Set<OpaqueHandleKind>>,
): void {
  if (depth > MAX_SCOPE_DEPTH) return;
  switch (node.kind) {
    case "opaque": {
      if (path === "") return;
      const norm = normalizeCoveragePath(path);
      const handles = out.get(norm) ?? new Set<OpaqueHandleKind>();
      handles.add(node.handle);
      out.set(norm, handles);
      return;
    }
    case "array":
      collectOpaqueHandles(node.element, `${path}[]`, depth + 1, out);
      return;
    case "tuple":
      for (const element of node.elements) {
        collectOpaqueHandles(element.type, `${path}[]`, depth + 1, out);
      }
      return;
    case "object": {
      if (node.aliasName === "Font") return;
      if (node.properties.length === 0 && node.indexValue !== undefined) {
        collectOpaqueHandles(node.indexValue, `${path}.*`, depth + 1, out);
        return;
      }
      const numericKeys = node.properties
        .map((property) => property.name)
        .filter((name) => /^\d+$/u.test(name));
      const fields =
        numericKeys.length === node.properties.length &&
        node.properties.length > 0
          ? [node.properties[0]!]
          : node.properties;
      for (const field of fields) {
        if (field.name === "children" || field.name === "key") continue;
        collectOpaqueHandles(
          field.type,
          path === "" ? field.name : `${path}.${field.name}`,
          depth + 1,
          out,
        );
      }
      return;
    }
    case "union": {
      for (const member of flattenUnionMembers(node)) {
        if (member.kind === "opaque") {
          collectOpaqueHandles(member, path, depth, out);
        } else if (member.kind === "array") {
          collectOpaqueHandles(member.element, `${path}[]`, depth + 1, out);
        }
      }
      return;
    }
    case "cycle":
    case "literal":
    case "never":
    case "null":
    case "scalar":
      return;
  }
}

/**
 * Independently walks the entire compiler-extracted surface (every public component declaration
 * AND every public `*Options` bag) to prove that no discrete property was silently omitted from
 * the certified targets and that every opaque handle has a valid, non-stale exemption entry.
 */
export function assertSurfaceCompleteness(input: {
  readonly surface: PublicTypeSurface;
  readonly targets: readonly CoverageTarget[];
  readonly optionTargets: readonly OptionCoverageTarget[];
  readonly opaqueExemptions: readonly OpaquePropertyExemption[];
}): void {
  const failures: string[] = [];

  const coveredDeclPaths = new Set<string>();
  const coveredLayoutKeys = new Set<string>();
  for (const target of input.targets) {
    for (const slot of deriveCoverageSlots(input.surface, target)) {
      const norm = normalizeCoveragePath(slot.path);
      coveredDeclPaths.add(`${target.declaration}\u0000${norm}`);
      const layoutMatch = /(?:^|\.)style\.([^.]+)$/u.exec(norm);
      if (layoutMatch !== null && layoutPropertyNames.has(layoutMatch[1]!)) {
        coveredLayoutKeys.add(layoutMatch[1]!);
      }
    }
  }

  const expectedOpaque = new Map<string, Set<OpaqueHandleKind>>();
  const expectedLayoutKeys = new Set<string>();

  for (const declaration of input.surface.declarations) {
    const props = declaration.vanilla?.props ?? declaration.react?.props;
    if (props === undefined) continue;
    const owner = `decl:${declaration.kind}`;

    const opaqueMap = new Map<string, Set<OpaqueHandleKind>>();
    collectOpaqueHandles(props, "", 0, opaqueMap);
    for (const [path, handles] of opaqueMap) {
      expectedOpaque.set(`${owner}\u0000${path}`, handles);
    }

    // Framework-only bridge declarations (`vanilla === undefined`, e.g. `mount`) have no authored
    // discrete slots; their opaque handle props are still audited via `expectedOpaque` above.
    if (
      declaration.vanilla === undefined &&
      declaration.capability === undefined
    ) {
      continue;
    }

    const fullState: DeriveState = {
      declaration: declaration.kind,
      slots: new Map(),
      presencePaths: new Set(),
      layoutContext: undefined,
      variants: [],
    };
    visitNode(props, "", 0, fullState);
    for (const rawPath of fullState.slots.keys()) {
      const norm = normalizeCoveragePath(rawPath);
      if (isLayoutSlotPath(norm)) {
        const layoutKey = /(?:^|\.)style\.([^.]+)$/u.exec(norm)![1]!;
        expectedLayoutKeys.add(layoutKey);
        continue;
      }
      if (!coveredDeclPaths.has(`${declaration.kind}\u0000${norm}`)) {
        failures.push(
          `public discrete property ${owner} ${norm} is not covered by any certified target`,
        );
      }
    }
  }

  for (const layoutKey of expectedLayoutKeys) {
    if (!coveredLayoutKeys.has(layoutKey)) {
      failures.push(
        `public layout property style.${layoutKey} is not covered by any layout-mode target`,
      );
    }
  }

  const optionTargetKeys = new Set(
    input.optionTargets.map((target) => `${target.module}:${target.typeName}`),
  );
  const coveredOptionPaths = new Set<string>();
  for (const target of input.optionTargets) {
    for (const slot of deriveOptionSlots(input.surface, target)) {
      coveredOptionPaths.add(
        `${target.module}:${target.typeName}\u0000${normalizeCoveragePath(slot.path)}`,
      );
    }
  }

  for (const option of input.surface.options) {
    const key = `${option.module}:${option.typeName}`;
    const owner = `opt:${key}`;
    if (!optionTargetKeys.has(key)) {
      failures.push(`public option type ${owner} has no coverage target`);
    }
    const opaqueMap = new Map<string, Set<OpaqueHandleKind>>();
    collectOpaqueHandles(option.type, "", 0, opaqueMap);
    for (const [path, handles] of opaqueMap) {
      expectedOpaque.set(`${owner}\u0000${path}`, handles);
    }
    const state: DeriveState = {
      slots: new Map(),
      presencePaths: new Set(),
      layoutContext: undefined,
      variants: [],
    };
    visitNode(option.type, "", 0, state);
    for (const rawPath of state.slots.keys()) {
      const norm = normalizeCoveragePath(rawPath);
      if (!coveredOptionPaths.has(`${key}\u0000${norm}`)) {
        failures.push(
          `public option discrete property ${owner} ${norm} is not covered by any option target`,
        );
      }
    }
  }

  const registeredOpaque = new Map<string, OpaquePropertyExemption>();
  for (const exemption of input.opaqueExemptions) {
    if (exemption.reason.trim() === "") {
      failures.push(
        `opaque exemption ${exemption.owner} ${exemption.path} (${exemption.handle}) is missing a reason`,
      );
    }
    const key = `${exemption.owner}\u0000${normalizeCoveragePath(exemption.path)}\u0000${exemption.handle}`;
    if (registeredOpaque.has(key)) {
      failures.push(
        `duplicate opaque exemption ${exemption.owner} ${exemption.path} (${exemption.handle})`,
      );
    }
    registeredOpaque.set(key, exemption);
  }

  for (const [ownerPath, handles] of expectedOpaque) {
    const [owner, path] = ownerPath.split("\u0000") as [string, string];
    for (const handle of handles) {
      const key = `${owner}\u0000${path}\u0000${handle}`;
      if (!registeredOpaque.has(key)) {
        failures.push(
          `opaque public property ${owner} ${path} (${handle}) is missing from the machine-checked exemption table`,
        );
      }
    }
  }

  for (const [key, exemption] of registeredOpaque) {
    const [owner, path, handle] = key.split("\u0000") as [
      string,
      string,
      OpaqueHandleKind,
    ];
    const expectedHandles = expectedOpaque.get(`${owner}\u0000${path}`);
    if (expectedHandles === undefined || !expectedHandles.has(handle)) {
      failures.push(
        `stale or mismatched opaque exemption ${exemption.owner} ${exemption.path} (${exemption.handle})`,
      );
    }
  }

  if (failures.length > 0) {
    throw new CoverageCertificationError(emptyCertificate(), failures);
  }
}

// ---------------------------------------------------------------------------
// Tuple enumeration & strict target-id observation
// ---------------------------------------------------------------------------

function chooseCombinations<T>(
  values: readonly T[],
  count: number,
): readonly (readonly T[])[] {
  if (count === 0) return [[]];
  const result: T[][] = [];
  const choose = (start: number, picked: T[]): void => {
    if (picked.length === count) {
      result.push([...picked]);
      return;
    }
    for (let index = start; index < values.length; index += 1) {
      picked.push(values[index]!);
      choose(index + 1, picked);
      picked.pop();
    }
  };
  choose(0, []);
  return result;
}

function valueProducts(
  slots: readonly SlotDomain[],
): readonly (readonly (readonly [string, unknown])[])[] {
  const result: (readonly [string, unknown])[][] = [];
  const current: [string, unknown][] = [];
  const visit = (index: number): void => {
    if (index === slots.length) {
      result.push([...current]);
      return;
    }
    const slot = slots[index]!;
    for (const value of slot.values) {
      current.push([slot.path, value]);
      visit(index + 1);
      current.pop();
    }
  };
  visit(0);
  return result;
}

function tupleKey(
  specId: string,
  entries: readonly (readonly [string, unknown])[],
): string {
  const sorted = [...entries].sort((left, right) =>
    left[0].localeCompare(right[0]),
  );
  return [
    specId,
    ...sorted.map(([path, value]) => `${path}=${canonical(value)}`),
  ].join("\u0000");
}

function enumerateTheoreticalTuples(
  specId: string,
  slots: readonly SlotDomain[],
  strength: number,
): Set<string> {
  if (slots.length === 0) return new Set();
  const width = Math.min(strength, slots.length);
  const tuples = new Set<string>();
  for (const combination of chooseCombinations(slots, width)) {
    for (const values of valueProducts(combination)) {
      tuples.add(tupleKey(specId, values));
    }
  }
  return tuples;
}

type FlatProps = ReadonlyMap<string, unknown>;

function flattenProps(
  value: unknown,
  path: string,
  out: Map<string, unknown>,
): void {
  if (typeof value !== "object" || value === null) {
    if (path !== "") out.set(path, value);
    return;
  }
  if (value instanceof Uint8Array || value instanceof Date) return;
  if (Array.isArray(value)) {
    for (let index = 0; index < value.length; index += 1) {
      flattenProps(value[index], `${path}[${index}]`, out);
    }
    return;
  }
  for (const [key, child] of Object.entries(value)) {
    flattenProps(child, path === "" ? key : `${path}.${key}`, out);
  }
}

function readPath(value: unknown, segments: readonly PathSegment[]): unknown {
  let current = value;
  for (const segment of segments) {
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

function flattenDocumentNode(
  node: CommonNode,
  presencePaths: readonly string[],
): FlatProps {
  const out = new Map<string, unknown>();
  flattenProps(node.props, "", out);
  for (const path of presencePaths) {
    const raw = readPath(node.props, parsePath(path));
    if (typeof raw === "boolean") {
      out.set(path, raw);
    } else {
      out.set(
        path,
        raw !== undefined && raw !== null && typeof raw === "object",
      );
    }
  }
  return out;
}

function observedTuplesForFlat(
  specId: string,
  domainByPath: ReadonlyMap<string, ReadonlySet<string>>,
  flat: FlatProps,
  strength: number,
  expectedWidth: number,
  out: Set<string>,
): void {
  const assigned: (readonly [string, string])[] = [];
  for (const [path, value] of flat) {
    const domain = domainByPath.get(path);
    if (domain === undefined) continue;
    const canon = canonical(value);
    if (domain.has(canon)) assigned.push([path, `${path}=${canon}`]);
  }
  if (assigned.length < expectedWidth || expectedWidth === 0) return;
  const width = Math.min(strength, expectedWidth);
  assigned.sort((left, right) => left[0].localeCompare(right[0]));
  if (width === 1) {
    for (const [, entry] of assigned) {
      out.add(`${specId}\u0000${entry}`);
    }
    return;
  }
  if (width === 2) {
    for (let i = 0; i < assigned.length; i += 1) {
      const prefix = `${specId}\u0000${assigned[i]![1]}\u0000`;
      for (let j = i + 1; j < assigned.length; j += 1) {
        out.add(prefix + assigned[j]![1]);
      }
    }
    return;
  }
  for (const combination of chooseCombinations(assigned, width)) {
    out.add([specId, ...combination.map(([, entry]) => entry)].join("\u0000"));
  }
}

function domainMap(
  slots: readonly SlotDomain[],
): ReadonlyMap<string, ReadonlySet<string>> {
  return new Map(
    slots.map((slot) => [
      slot.path,
      new Set(slot.values.map((value) => canonical(value))),
    ]),
  );
}

function findTargetNodes(
  surface: PublicTypeSurface,
  document: CommonNode,
  verifiedDeck: CertifierVerifiedDeck,
  declaration: string,
): readonly CommonNode[] {
  if (declaration === "deck") return [document];
  const needsId = hasAuthoringIdProp(surface, declaration);
  if (needsId) {
    if (verifiedDeck.targetIds.length === 0) {
      throw new CoverageCertificationError(emptyCertificate(), [
        `Verified deck ${verifiedDeck.specId} (${declaration}) must list unique authoring targetIds; sibling-node fallback is forbidden.`,
      ]);
    }
    const targetIdSet = new Set(verifiedDeck.targetIds);
    if (targetIdSet.size !== verifiedDeck.targetIds.length) {
      throw new CoverageCertificationError(emptyCertificate(), [
        `Verified deck ${verifiedDeck.specId} contains duplicate entries in targetIds.`,
      ]);
    }
    const byId = new Map<string, CommonNode[]>();
    walkDocumentNodes(document, (node) => {
      const id = node.props["id"];
      if (typeof id !== "string" || !targetIdSet.has(id)) return;
      const bucket = byId.get(id) ?? [];
      bucket.push(node);
      byId.set(id, bucket);
    });
    const targets: CommonNode[] = [];
    for (const id of verifiedDeck.targetIds) {
      const matches = byId.get(id) ?? [];
      if (matches.length !== 1) {
        throw new CoverageCertificationError(emptyCertificate(), [
          `Verified deck ${verifiedDeck.specId} contains ${matches.length} nodes with target id ${JSON.stringify(id)}; each authoring id must match exactly one target node.`,
        ]);
      }
      if (matches[0]!.type !== declaration) {
        throw new CoverageCertificationError(emptyCertificate(), [
          `Target id ${JSON.stringify(id)} in ${verifiedDeck.specId} resolves to ${JSON.stringify(matches[0]!.type)}, expected ${JSON.stringify(declaration)}.`,
        ]);
      }
      targets.push(matches[0]!);
    }
    return targets;
  }

  // Declarations without an authoring `id` prop (`section`, `motion-scope`, `motion-step`):
  // collect nodes of that exact type; templates must not add helper siblings of the same type.
  const matches: CommonNode[] = [];
  walkDocumentNodes(document, (node) => {
    if (node.type === declaration) matches.push(node);
  });
  if (matches.length === 0) {
    throw new CoverageCertificationError(emptyCertificate(), [
      `Verified deck ${verifiedDeck.specId} contains zero ${declaration} nodes.`,
    ]);
  }
  return matches;
}

// ---------------------------------------------------------------------------
// Independent minimal rejection-certificate verification via public `resolve`
// ---------------------------------------------------------------------------

function clonePlain<T>(value: T): T {
  if (value instanceof Uint8Array) return new Uint8Array(value) as T;
  if (value instanceof Date) return new Date(value.getTime()) as T;
  if (Array.isArray(value)) return value.map((item) => clonePlain(item)) as T;
  if (typeof value === "object" && value !== null) {
    const out: Record<string, unknown> = {};
    for (const [key, item] of Object.entries(value)) {
      out[key] = clonePlain(item);
    }
    return out as T;
  }
  return value;
}

function setPath(
  target: Record<string, unknown>,
  path: string,
  value: unknown,
): void {
  const segments = parsePath(path);
  let current: Record<string, unknown> | unknown[] = target;
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]!;
    const last = index === segments.length - 1;
    if (segment.arrayIndex) {
      if (!Array.isArray(current)) {
        throw new Error(
          `Path segment [${segment.key}] expects an array in ${path}.`,
        );
      }
      const pos = Number(segment.key);
      if (last) {
        current[pos] = value;
        return;
      }
      let next = current[pos];
      if (typeof next !== "object" || next === null) {
        next = segments[index + 1]?.arrayIndex ? [] : {};
        current[pos] = next;
      }
      current = next as Record<string, unknown> | unknown[];
      continue;
    }
    if (Array.isArray(current)) {
      throw new Error(
        `Path segment ${segment.key} expects an object in ${path}.`,
      );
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

const minimalDeckProps: DeckAuthorProps = { width: 1280, height: 720 };

const minimalCanvasStyle = {
  position: "absolute" as const,
  left: 40,
  top: 40,
  width: 160,
  height: 90,
  background: "#2563EB" as const,
};

const minimalPng = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
);

const minimalMp4 = new Uint8Array(
  Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
);

const minimalWav = (() => {
  const bytes = new Uint8Array(128_044);
  bytes.set(
    Buffer.from(
      "5249464624f4010057415645666d74201000000001000100803e0000007d0000020010006461746100f40100",
      "hex",
    ),
  );
  return bytes;
})();

function defaultMinimalProps(
  declaration: string,
  layoutContext: LayoutContext | undefined,
): Record<string, unknown> {
  switch (declaration) {
    case "deck":
      return { width: 1280, height: 720 };
    case "slide":
      return { id: "certifier-slide" };
    case "slide-master":
      return {
        id: "certifier-master",
        name: "Certifier Master",
        preserve: true,
      };
    case "slide-layout":
      return {
        id: "certifier-layout",
        name: "Certifier Layout",
        type: "obj",
        preserve: true,
      };
    case "placeholder":
      return {
        id: "certifier-placeholder",
        placeholder: "content",
        style: minimalCanvasStyle,
      };
    case "section":
      return { name: "Certifier Section" };
    case "motion-scope":
      return { mode: "parallel", delay: 0 };
    case "motion-step":
      return { n: 1 };
    case "line":
      return {
        id: "certifier-line",
        from: { id: "certifier-line-source", port: "right" },
        to: { id: "certifier-line-target", port: "left" },
        routing: "straight",
        stroke: { color: "#0F172A", width: 1 },
      };
    case "image":
      return {
        id: "certifier-image",
        src: minimalPng,
        fit: "contain",
        style: minimalCanvasStyle,
      };
    case "video":
      return {
        id: "certifier-video",
        src: minimalMp4,
        style: minimalCanvasStyle,
      };
    case "audio":
      return {
        id: "certifier-audio",
        src: minimalWav,
        style: { position: "absolute", left: 40, top: 40 },
      };
    case "table":
      return {
        id: "certifier-table",
        columns: [180, 180],
        style: { position: "absolute", left: 40, top: 40, width: 360 },
      };
    case "row":
      return { id: "certifier-row", style: { height: 48 } };
    case "cell":
      return { id: "certifier-cell" };
    case "chart":
      return {
        id: "certifier-chart",
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 360,
          height: 220,
        },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["A", "B"] },
            series: [{ name: "S1", values: [10, 20] }],
          },
        ],
      };
    case "text":
      return { id: "certifier-text", style: minimalCanvasStyle };
    case "paragraph":
      return { id: "certifier-paragraph" };
    case "span":
    case "sup":
    case "sub":
    case "slide-number":
    case "date-time":
    case "notes":
      return { id: `certifier-${declaration}` };
    case "comment":
      return {
        id: "certifier-comment",
        author: "Certifier",
        initials: "CT",
        position: { x: 24, y: 24 },
      };
    case "group":
      return { id: "certifier-group", style: minimalCanvasStyle };
    case "box":
      if (layoutContext === "flex-container") {
        return {
          id: "certifier-box",
          style: {
            display: "flex",
            flexDirection: "row",
            position: "absolute",
            left: 40,
            top: 40,
            width: 320,
            height: 160,
            background: "#EFF6FF",
          },
        };
      }
      if (layoutContext === "grid-container") {
        return {
          id: "certifier-box",
          style: {
            display: "grid",
            gridTemplateColumns: "140px 140px",
            gridTemplateRows: "80px 80px",
            position: "absolute",
            left: 40,
            top: 40,
            width: 320,
            height: 180,
            background: "#EFF6FF",
          },
        };
      }
      return {
        id: "certifier-box",
        style: {
          display: "block",
          ...minimalCanvasStyle,
          background: "#EFF6FF",
        },
      };
    case "shape":
      if (layoutContext === "flex-item" || layoutContext === "grid-item") {
        return {
          id: "certifier-shape",
          style: { width: 120, height: 80, background: "#2563EB" },
        };
      }
      return { id: "certifier-shape", style: minimalCanvasStyle };
    default:
      return {};
  }
}

function buildMinimalDocumentForProps(
  declaration: string,
  layoutContext: LayoutContext | undefined,
  rawProps: Record<string, unknown>,
  rejection: CertifierRejection,
): CommonNode {
  const props = rawProps as never;
  const singleSlide = (node: CommonNode): CommonNode =>
    deck(minimalDeckProps).append(
      slide({ id: "certifier-rejection-slide" }).append(node),
    );
  switch (declaration) {
    case "deck":
      return deck(props).append(slide({ id: "certifier-deck-slide" }));
    case "slide":
      return deck(minimalDeckProps).append(slide(props));
    case "slide-master": {
      const def = defineSlideLayout({
        id: "certifier-master-layout",
        name: "Certifier Master Layout",
        type: "obj",
        preserve: true,
      });
      return deck(minimalDeckProps).append(
        slideMaster(props).append(slideLayout(def)),
        slide({ id: "certifier-master-slide", layout: def }),
      );
    }
    case "slide-layout": {
      const def = defineSlideLayout(props);
      return deck(minimalDeckProps).append(
        slideMaster({
          id: "certifier-layout-master",
          name: "Certifier Master",
          preserve: true,
        }).append(slideLayout(def)),
        slide({ id: "certifier-layout-slide", layout: def }),
      );
    }
    case "placeholder": {
      const def = defineSlideLayout({
        id: "certifier-ph-layout",
        name: "Certifier Placeholder Layout",
        type: "obj",
        preserve: true,
        placeholders: {
          content: {
            type: "obj",
            idx: 1,
            style: {
              position: "absolute",
              left: 40,
              top: 40,
              width: 320,
              height: 160,
            },
          },
        },
      });
      return deck(minimalDeckProps).append(
        slideMaster({
          id: "certifier-ph-master",
          name: "Certifier Master",
          preserve: true,
        }).append(slideLayout(def)),
        slide({ id: "certifier-ph-slide", layout: def }).append(
          placeholder(props),
        ),
      );
    }
    case "section":
      return deck(minimalDeckProps).append(
        section(props).append(slide({ id: "certifier-section-slide" })),
      );
    case "motion-scope":
      return singleSlide(
        step({ n: 1 }).append(
          motionScope(createMotionScopeHandle(), props).append(
            shape({ id: "certifier-scope-shape", style: minimalCanvasStyle }),
          ),
        ),
      );
    case "motion-step":
      return singleSlide(
        step(props).append(
          shape({
            id: "certifier-step-shape",
            enter: fade({ duration: 200 }),
            style: minimalCanvasStyle,
          }),
        ),
      );
    case "line": {
      const from = (rawProps["from"] ?? {}) as { readonly id?: string };
      const to = (rawProps["to"] ?? {}) as { readonly id?: string };
      const fromId = from.id ?? "certifier-line-source";
      const toId = to.id ?? "certifier-line-target";
      return deck(minimalDeckProps).append(
        slide({ id: "certifier-line-slide" }).append(
          shape({ id: fromId, style: minimalCanvasStyle }),
          shape({
            id: toId,
            style: { ...minimalCanvasStyle, left: 320 },
          }),
          line(props),
        ),
      );
    }
    case "table":
      return singleSlide(
        table(props).append(
          row({ id: "certifier-table-row", style: { height: 48 } }).append(
            cell("A", { id: "certifier-table-cell-a" }),
            cell("B", { id: "certifier-table-cell-b" }),
          ),
        ),
      );
    case "row":
      return singleSlide(
        table({
          id: "certifier-row-table",
          columns: [180, 180],
          style: { position: "absolute", left: 40, top: 40, width: 360 },
        }).append(
          row(props).append(
            cell("A", { id: "certifier-row-cell-a" }),
            cell("B", { id: "certifier-row-cell-b" }),
          ),
        ),
      );
    case "cell":
      return singleSlide(
        table({
          id: "certifier-cell-table",
          columns: [180, 180],
          style: { position: "absolute", left: 40, top: 40, width: 360 },
        }).append(
          row({ id: "certifier-cell-row", style: { height: 48 } }).append(
            cell(props),
            cell("B", { id: "certifier-cell-b" }),
          ),
        ),
      );
    case "text":
      return singleSlide(
        text(props).append(
          paragraph(undefined, { id: "certifier-text-p" }).append(
            span("probe", { id: "certifier-text-span" }),
          ),
        ),
      );
    case "paragraph":
      return singleSlide(
        text(
          paragraph(props).append(
            span("probe", { id: "certifier-paragraph-span" }),
          ),
          {
            id: "certifier-paragraph-text",
            style: minimalCanvasStyle,
          },
        ),
      );
    case "span":
    case "sup":
    case "sub":
    case "slide-number":
    case "date-time": {
      const leaf =
        declaration === "span"
          ? span("probe", props)
          : declaration === "sup"
            ? sup("probe", props)
            : declaration === "sub"
              ? sub("probe", props)
              : declaration === "slide-number"
                ? slideNumber(props)
                : dateTime(props);
      return singleSlide(
        text(paragraph(leaf, { id: "certifier-rich-p" }), {
          id: "certifier-rich-text",
          style: minimalCanvasStyle,
        }),
      );
    }
    case "notes":
      return singleSlide(notes("probe", props));
    case "comment":
      return singleSlide(comment(props, "probe"));
    case "group":
      return singleSlide(
        group(props).append(
          shape({ id: "certifier-group-child", style: minimalCanvasStyle }),
        ),
      );
    case "chart":
      return singleSlide(chart(props));
    case "image":
      return singleSlide(image(props));
    case "video":
      return singleSlide(video(props));
    case "audio":
      return singleSlide(audio(props));
    case "box": {
      const container = box(props).append(
        text(undefined, {
          id: "certifier-box-text",
          style: { width: 100, height: 24 },
        }).append(
          paragraph(undefined, { id: "certifier-box-p" }).append(
            span("probe", { id: "certifier-box-span" }),
          ),
        ),
        shape({
          id: "certifier-box-child",
          style: { width: 80, height: 40, background: "#2563EB" },
        }),
      );
      return singleSlide(container);
    }
    case "shape": {
      const node = shape(props);
      if (layoutContext === "flex-item" || layoutContext === "grid-item") {
        const hostStyle =
          layoutContext === "flex-item"
            ? {
                display: "flex" as const,
                flexDirection: "row" as const,
                position: "absolute" as const,
                left: 32,
                top: 32,
                width: 480,
                height: 240,
              }
            : {
                display: "grid" as const,
                gridTemplateColumns: "200px 200px",
                gridTemplateRows: "100px 100px",
                position: "absolute" as const,
                left: 32,
                top: 32,
                width: 440,
                height: 220,
              };
        const host = box({ id: "certifier-layout-host", style: hostStyle });
        host.append(node);
        if (layoutContext === "flex-item") {
          host.append(
            shape({
              id: "certifier-layout-sibling",
              style: { width: 120, height: 40, background: "#059669" },
            }),
          );
        }
        return singleSlide(host);
      }
      return singleSlide(node);
    }
    default:
      throw new InvalidRejectionCertificateError(
        rejection,
        `no minimal public document builder is registered for declaration ${JSON.stringify(declaration)}`,
      );
  }
}

function normalizeVariedObjectProps(
  props: Record<string, unknown>,
  variedSlots: readonly VariedSlot[],
): void {
  for (const slot of variedSlots) {
    if (
      slot.path.startsWith("publishStart.") ||
      slot.path.startsWith("publishEnd.")
    ) {
      const key = slot.path.split(".")[0]!;
      const moment = props[key] as Record<string, unknown> | undefined;
      if (moment !== undefined && typeof moment === "object") {
        moment["type"] = "motion-moment";
        if (typeof moment["scope"] !== "string" || moment["scope"] === "") {
          moment["scope"] = "certifier-scope";
        }
        if (moment["point"] === "named") {
          moment["name"] = "certifier-cue";
        } else {
          delete moment["name"];
        }
      }
    } else if (slot.path.startsWith("startAt.")) {
      const startAt = props["startAt"] as Record<string, unknown> | undefined;
      if (startAt !== undefined && typeof startAt === "object") {
        if (startAt["type"] === "motion-offset") {
          startAt["moment"] = {
            type: "motion-moment",
            scope: "certifier-scope",
            point: "start",
          };
          startAt["offsetMs"] = 0;
        } else {
          startAt["type"] = "motion-moment";
          startAt["scope"] = "certifier-scope";
          startAt["point"] = "start";
        }
      }
    }
  }
}

function assertRejectionShape(
  rejection: CertifierRejection | OptionRejection,
  strength: number,
  domains: ReadonlyMap<string, ReadonlySet<string>>,
  presencePaths: ReadonlySet<string>,
): void {
  if (rejection.isolatedCaseCount !== 1) {
    throw new InvalidRejectionCertificateError(
      rejection,
      "rejection must be confirmed by exactly one isolated case",
    );
  }
  if (rejection.diagnostics.length === 0) {
    throw new InvalidRejectionCertificateError(
      rejection,
      "rejection must carry at least one BuildDiagnostic",
    );
  }
  for (const diagnostic of rejection.diagnostics) {
    if (diagnostic.code.trim() === "" || diagnostic.path.trim() === "") {
      throw new InvalidRejectionCertificateError(
        rejection,
        "every BuildDiagnostic must have a non-empty code and path",
      );
    }
  }
  if (rejection.variedSlots.length === 0) {
    throw new InvalidRejectionCertificateError(
      rejection,
      "rejection must vary at least one property",
    );
  }
  if (rejection.variedSlots.length > strength) {
    throw new InvalidRejectionCertificateError(
      rejection,
      `a minimal rejection may vary at most ${strength} properties, received ${rejection.variedSlots.length}`,
    );
  }
  const seenPaths = new Set<string>();
  for (const slot of rejection.variedSlots) {
    if (seenPaths.has(slot.path)) {
      throw new InvalidRejectionCertificateError(
        rejection,
        `property ${JSON.stringify(slot.path)} is varied more than once`,
      );
    }
    seenPaths.add(slot.path);
    const domain = domains.get(slot.path);
    if (domain === undefined || !domain.has(canonical(slot.value))) {
      throw new InvalidRejectionCertificateError(
        rejection,
        `property ${JSON.stringify(slot.path)} value ${JSON.stringify(slot.value)} is not part of the derived coverage domain`,
      );
    }
    if (presencePaths.has(slot.path) && typeof slot.value !== "boolean") {
      throw new InvalidRejectionCertificateError(
        rejection,
        `presence property ${JSON.stringify(slot.path)} must vary as a boolean`,
      );
    }
  }
}

async function verifyComponentRejectionCertificate(
  rejection: CertifierRejection,
  verifiedBaselines: Set<string>,
): Promise<void> {
  const baseProps =
    rejection.contextProps === undefined
      ? defaultMinimalProps(rejection.declaration, rejection.layoutContext)
      : clonePlain(rejection.contextProps);

  // 1. Independently verify the minimal baseline WITHOUT `variedSlots` succeeds in public `resolve`.
  const baselineKey = `${rejection.declaration}\u0000${rejection.layoutContext ?? ""}\u0000${JSON.stringify(baseProps)}`;
  if (!verifiedBaselines.has(baselineKey)) {
    try {
      const baselineDoc = buildMinimalDocumentForProps(
        rejection.declaration,
        rejection.layoutContext,
        clonePlain(baseProps),
        rejection,
      );
      await resolve(baselineDoc);
    } catch (error) {
      throw new InvalidRejectionCertificateError(
        rejection,
        `minimal baseline without variedSlots failed resolve (${error instanceof Error ? error.message : String(error)}); cannot attribute rejection to variedSlots`,
      );
    }
    verifiedBaselines.add(baselineKey);
  }

  // 2. Apply ONLY `variedSlots` onto the verified baseline and require public `resolve` to throw BuildError.
  const perturbedProps = clonePlain(baseProps);
  for (const slot of rejection.variedSlots) {
    setPath(perturbedProps, slot.path, clonePlain(slot.value));
  }
  normalizeVariedObjectProps(perturbedProps, rejection.variedSlots);

  let thrown: BuildError | undefined;
  try {
    const perturbedDoc = buildMinimalDocumentForProps(
      rejection.declaration,
      rejection.layoutContext,
      perturbedProps,
      rejection,
    );
    await resolve(perturbedDoc);
  } catch (error) {
    if (!(error instanceof BuildError)) {
      throw new InvalidRejectionCertificateError(
        rejection,
        `minimal public resolve threw ${error instanceof Error ? error.name : typeof error} instead of BuildError`,
      );
    }
    thrown = error;
  }
  if (thrown === undefined) {
    throw new InvalidRejectionCertificateError(
      rejection,
      "minimal public resolve accepted the claimed rejection without raising BuildError",
    );
  }
}

async function verifyOptionRejectionCertificate(
  rejection: OptionRejection,
  verifyEmitOption?: (
    optionKey: string,
    optionBag: Readonly<Record<string, unknown>>,
  ) => Promise<void>,
): Promise<void> {
  const optionBag: Record<string, unknown> = {};
  for (const slot of rejection.variedSlots) {
    setPath(optionBag, slot.path, clonePlain(slot.value));
  }
  if (
    typeof optionBag["target"] === "object" &&
    optionBag["target"] !== null &&
    !Array.isArray(optionBag["target"]) &&
    (optionBag["target"] as Record<string, unknown>)["name"] === undefined
  ) {
    (optionBag["target"] as Record<string, unknown>)["name"] =
      "certifier-target";
  }
  const minimalDeck = () =>
    deck(minimalDeckProps).append(
      slide({ id: "certifier-option-slide" }).append(
        shape({ id: "certifier-option-shape", style: minimalCanvasStyle }),
      ),
    );
  const key = `${rejection.module}:${rejection.typeName}`;
  let threw = false;
  try {
    switch (key) {
      case "root:ResolveOptions":
        await resolve(minimalDeck(), optionBag as never);
        break;
      case "root:EmitOptions":
      case "root:BuildOptions":
      case "node:NodeBuildOptions":
      case "node:BuildFromSourceOptions":
        if (verifyEmitOption === undefined) {
          throw new InvalidRejectionCertificateError(
            rejection,
            `no emit-option verifier provided for ${key}`,
          );
        }
        await verifyEmitOption(key, optionBag);
        break;
      case "root:PreviewOptions":
        await preview(minimalDeck(), optionBag as never);
        break;
      case "preview:PreviewOptions":
        await previewEntry(minimalDeck(), optionBag as never);
        break;
      case "root:CodegenOptions":
        codegen(minimalDeck(), optionBag as never);
        break;
      case "root:FontOptions":
        font("Certifier Probe", [], optionBag as never);
        break;
      case "root:PathOptions":
        customPath("M0 0 L10 10 Z", {
          viewBox: [10, 10],
          ...optionBag,
        } as never);
        break;
      case "root:EffectOptions":
        await resolve(
          deck(minimalDeckProps).append(
            slide({ id: "certifier-effect-slide" }).append(
              shape({
                id: "certifier-effect-shape",
                enter: fade(optionBag as never),
                style: minimalCanvasStyle,
              }),
            ),
          ),
        );
        break;
      case "root:InstantEffectOptions":
        await resolve(
          deck(minimalDeckProps).append(
            slide({ id: "certifier-effect-slide" }).append(
              shape({
                id: "certifier-effect-shape",
                enter: appear(optionBag as never),
                style: minimalCanvasStyle,
              }),
            ),
          ),
        );
        break;
      case "root:SpinOptions":
        await resolve(
          deck(minimalDeckProps).append(
            slide({ id: "certifier-effect-slide" }).append(
              shape({
                id: "certifier-effect-shape",
                emphasis: spin(optionBag as never),
                style: minimalCanvasStyle,
              }),
            ),
          ),
        );
        break;
      case "node:NodeResolveOptions":
      case "node:ResolveFromSourceOptions":
        await nodeResolve(minimalDeck(), {
          useSystemFonts: false,
          ...optionBag,
        } as never);
        break;
      case "node:NodePreviewOptions":
      case "node:PreviewFromSourceOptions":
        await previewPng(minimalDeck(), {
          useSystemFonts: false,
          pages: [1],
          dpi: 72,
          ...optionBag,
        } as never);
        break;
      default:
        throw new InvalidRejectionCertificateError(
          rejection,
          `no independent public option verifier registered for ${key}`,
        );
    }
  } catch (error) {
    if (error instanceof InvalidRejectionCertificateError) {
      throw error;
    }
    if (
      error instanceof BuildError ||
      error instanceof CapabilityError ||
      error instanceof CodegenError
    ) {
      threw = true;
    } else {
      throw new InvalidRejectionCertificateError(
        rejection,
        `option verifier threw unexpected ${error instanceof Error ? error.name : typeof error}`,
      );
    }
  }
  if (!threw) {
    throw new InvalidRejectionCertificateError(
      rejection,
      `public ${key} accepted the claimed rejection without raising BuildError`,
    );
  }
}

function rejectedTuplesForCertificate(
  rejection: CertifierRejection | OptionRejection,
  slots: readonly SlotDomain[],
  strength: number,
): readonly string[] {
  const variedPaths = new Set(rejection.variedSlots.map((slot) => slot.path));
  const entries = rejection.variedSlots.map(
    (slot) => [slot.path, slot.value] as const,
  );
  const width = Math.min(strength, slots.length);
  if (entries.length === width) return [tupleKey(rejection.specId, entries)];
  const remaining = slots.filter((slot) => !variedPaths.has(slot.path));
  const extension = chooseCombinations(remaining, width - entries.length);
  const keys: string[] = [];
  for (const combination of extension) {
    for (const values of valueProducts(combination)) {
      keys.push(tupleKey(rejection.specId, [...entries, ...values]));
    }
  }
  return keys;
}

/**
 * Compact `Uint8Array` pairwise evaluator for `strength === 2` (`slots.length >= 2`).
 * Mathematically identical to `enumerateTheoreticalTuples` + `observedTuplesForFlat` +
 * `rejectedTuplesForCertificate`, without allocating millions of intermediate tuple strings.
 */
function certifyPairwiseTarget(options: {
  readonly specId: string;
  readonly slots: readonly SlotDomain[];
  readonly flats: Iterable<ReadonlyMap<string, unknown>>;
  readonly rejections: readonly (CertifierRejection | OptionRejection)[];
  readonly missing: string[];
}): SpecCoverage {
  const { specId, slots, flats, rejections, missing } = options;
  const n = slots.length;
  const lengths = slots.map((slot) => slot.values.length);
  const slotIndexByPath = new Map<string, number>();
  const valueIndexMaps: ReadonlyMap<string, number>[] = [];
  for (let i = 0; i < n; i += 1) {
    const slot = slots[i]!;
    slotIndexByPath.set(slot.path, i);
    const valMap = new Map<string, number>();
    for (let v = 0; v < slot.values.length; v += 1) {
      valMap.set(canonical(slot.values[v]), v);
    }
    valueIndexMaps.push(valMap);
  }

  const pairOffsets: number[][] = Array.from({ length: n }, () =>
    Array.from({ length: n }, () => 0),
  );
  let totalPairs = 0;
  for (let i = 0; i < n; i += 1) {
    const lenI = lengths[i]!;
    for (let j = i + 1; j < n; j += 1) {
      pairOffsets[i]![j] = totalPairs;
      totalPairs += lenI * lengths[j]!;
    }
  }

  const observed = new Uint8Array(totalPairs);
  const rejected = new Uint8Array(totalPairs);
  const rowIndices = new Int32Array(n);

  for (const flat of flats) {
    rowIndices.fill(-1);
    for (let i = 0; i < n; i += 1) {
      const value = flat.get(slots[i]!.path);
      if (value === undefined) continue;
      const idx = valueIndexMaps[i]!.get(canonical(value));
      if (idx !== undefined) rowIndices[i] = idx;
    }
    for (let i = 0; i < n; i += 1) {
      const vi = rowIndices[i]!;
      if (vi < 0) continue;
      const offsetsI = pairOffsets[i]!;
      for (let j = i + 1; j < n; j += 1) {
        const vj = rowIndices[j]!;
        if (vj < 0) continue;
        observed[offsetsI[j]! + vi * lengths[j]! + vj] = 1;
      }
    }
  }

  for (const rejection of rejections) {
    if (rejection.variedSlots.length === 1) {
      const only = rejection.variedSlots[0]!;
      const a = slotIndexByPath.get(only.path);
      if (a === undefined) continue;
      const va = valueIndexMaps[a]!.get(canonical(only.value));
      if (va === undefined) continue;
      for (let b = 0; b < n; b += 1) {
        if (b === a) continue;
        const low = a < b ? a : b;
        const high = a < b ? b : a;
        const base = pairOffsets[low]![high]!;
        const lenHigh = lengths[high]!;
        if (a < b) {
          const rowStart = base + va * lenHigh;
          for (let vb = 0; vb < lenHigh; vb += 1) rejected[rowStart + vb] = 1;
        } else {
          const lenLow = lengths[low]!;
          for (let vb = 0; vb < lenLow; vb += 1) {
            rejected[base + vb * lenHigh + va] = 1;
          }
        }
      }
    } else if (rejection.variedSlots.length === 2) {
      const first = rejection.variedSlots[0]!;
      const second = rejection.variedSlots[1]!;
      const a = slotIndexByPath.get(first.path);
      const b = slotIndexByPath.get(second.path);
      if (a === undefined || b === undefined || a === b) continue;
      const va = valueIndexMaps[a]!.get(canonical(first.value));
      const vb = valueIndexMaps[b]!.get(canonical(second.value));
      if (va === undefined || vb === undefined) continue;
      const [low, vLow, high, vHigh] = a < b ? [a, va, b, vb] : [b, vb, a, va];
      rejected[pairOffsets[low]![high]! + vLow * lengths[high]! + vHigh] = 1;
    }
  }

  let observedCount = 0;
  let rejectedCount = 0;
  let missingForSpec = 0;
  for (let i = 0; i < n; i += 1) {
    const slotI = slots[i]!;
    const lenI = lengths[i]!;
    for (let j = i + 1; j < n; j += 1) {
      const slotJ = slots[j]!;
      const lenJ = lengths[j]!;
      const base = pairOffsets[i]![j]!;
      for (let vi = 0; vi < lenI; vi += 1) {
        const rowBase = base + vi * lenJ;
        for (let vj = 0; vj < lenJ; vj += 1) {
          const idx = rowBase + vj;
          const isObs = observed[idx] === 1;
          const isRej = rejected[idx] === 1;
          if (isObs) observedCount += 1;
          if (isRej) rejectedCount += 1;
          if (!isObs && !isRej) {
            missingForSpec += 1;
            if (missing.length < 200) {
              const pair = [
                `${slotI.path}=${canonical(slotI.values[vi])}`,
                `${slotJ.path}=${canonical(slotJ.values[vj])}`,
              ].sort();
              missing.push(`${specId} | ${pair[0]} | ${pair[1]}`);
            }
          }
        }
      }
    }
  }

  return {
    specId,
    theoretical: totalPairs,
    observed: observedCount,
    rejected: rejectedCount,
    missing: missingForSpec,
  };
}

/**
 * Independently checks full public surface completeness (declarations, `*Options`, and opaque
 * exemptions), recomputes full `U` from `input.surface`, collects `O` strictly from target authoring
 * `id` nodes and passing option invocations, independently calls public `resolve`/option APIs to
 * verify every rejection certificate in `R`, and asserts `U \ (O ∪ R) = ∅`.
 */
export async function certifyCoverage(
  input: CertifierInput,
): Promise<CoverageCertificate> {
  if (!Number.isInteger(input.strength) || input.strength < 1) {
    throw new RangeError(`Coverage strength must be a positive integer.`);
  }
  const optionTargets = input.optionTargets ?? [];
  const opaqueExemptions = input.opaqueExemptions ?? [];
  const optionObservations = input.optionObservations ?? [];
  const confirmedOptionRejections = input.confirmedOptionRejections ?? [];

  const targetById = new Map(
    input.targets.map((target) => [target.specId, target]),
  );
  if (targetById.size !== input.targets.length) {
    throw new Error("Coverage targets contain duplicate spec ids.");
  }
  const optionTargetById = new Map(
    optionTargets.map((target) => [target.specId, target]),
  );
  if (optionTargetById.size !== optionTargets.length) {
    throw new Error("Option coverage targets contain duplicate spec ids.");
  }

  // Step 1: Independent surface completeness & machine-checked opaque exemptions.
  assertSurfaceCompleteness({
    surface: input.surface,
    targets: input.targets,
    optionTargets,
    opaqueExemptions,
  });

  // Step 2: Index verified decks and option observations.
  const verifiedBySpec = new Map<string, CertifierVerifiedDeck[]>();
  for (const verifiedDeck of input.verifiedDecks) {
    if (!targetById.has(verifiedDeck.specId)) {
      throw new Error(
        `Verified deck references unknown coverage target ${verifiedDeck.specId}.`,
      );
    }
    const bucket = verifiedBySpec.get(verifiedDeck.specId) ?? [];
    bucket.push(verifiedDeck);
    verifiedBySpec.set(verifiedDeck.specId, bucket);
  }
  for (const rejection of input.confirmedRejections) {
    if (!targetById.has(rejection.specId)) {
      throw new Error(
        `Rejection certificate references unknown coverage target ${rejection.specId}.`,
      );
    }
  }
  const optionObsBySpec = new Map<string, OptionValueObservation[]>();
  for (const obs of optionObservations) {
    if (!optionTargetById.has(obs.specId)) {
      throw new Error(
        `Option observation references unknown option target ${obs.specId}.`,
      );
    }
    const bucket = optionObsBySpec.get(obs.specId) ?? [];
    bucket.push(obs);
    optionObsBySpec.set(obs.specId, bucket);
  }
  for (const rejection of confirmedOptionRejections) {
    if (!optionTargetById.has(rejection.specId)) {
      throw new Error(
        `Option rejection references unknown option target ${rejection.specId}.`,
      );
    }
  }

  const coverage: SpecCoverage[] = [];
  const optionCoverage: SpecCoverage[] = [];
  const missing: string[] = [];
  const verifiedBaselines = new Set<string>();

  // Step 3: Certify component declarations.
  for (const target of input.targets) {
    const slots = deriveCoverageSlots(input.surface, target);
    const domains = domainMap(slots);
    const presencePaths = new Set(target.presencePaths ?? []);
    const targetRejections: CertifierRejection[] = [];
    for (const rejection of input.confirmedRejections) {
      if (rejection.specId !== target.specId) continue;
      if (rejection.declaration !== target.declaration) {
        throw new InvalidRejectionCertificateError(
          rejection,
          `declaration ${JSON.stringify(rejection.declaration)} does not match target declaration ${JSON.stringify(target.declaration)}`,
        );
      }
      assertRejectionShape(rejection, input.strength, domains, presencePaths);
      await verifyComponentRejectionCertificate(rejection, verifiedBaselines);
      targetRejections.push(rejection);
    }

    if (input.strength === 2 && slots.length >= 2) {
      const flats: ReadonlyMap<string, unknown>[] = [];
      for (const verifiedDeck of verifiedBySpec.get(target.specId) ?? []) {
        const nodes = findTargetNodes(
          input.surface,
          verifiedDeck.document,
          verifiedDeck,
          target.declaration,
        );
        for (const node of nodes) {
          flats.push(flattenDocumentNode(node, target.presencePaths ?? []));
        }
      }
      coverage.push(
        certifyPairwiseTarget({
          specId: target.specId,
          slots,
          flats,
          rejections: targetRejections,
          missing,
        }),
      );
      continue;
    }

    const theoretical = enumerateTheoreticalTuples(
      target.specId,
      slots,
      input.strength,
    );
    const width = Math.min(input.strength, slots.length);

    const observed = new Set<string>();
    if (slots.length > 0) {
      for (const verifiedDeck of verifiedBySpec.get(target.specId) ?? []) {
        const nodes = findTargetNodes(
          input.surface,
          verifiedDeck.document,
          verifiedDeck,
          target.declaration,
        );
        for (const node of nodes) {
          observedTuplesForFlat(
            target.specId,
            domains,
            flattenDocumentNode(node, target.presencePaths ?? []),
            input.strength,
            width,
            observed,
          );
        }
      }
    }

    const rejected = new Set<string>();
    for (const rejection of targetRejections) {
      for (const key of rejectedTuplesForCertificate(
        rejection,
        slots,
        input.strength,
      )) {
        rejected.add(key);
      }
    }

    let missingForSpec = 0;
    for (const key of theoretical) {
      if (observed.has(key) || rejected.has(key)) continue;
      missingForSpec += 1;
      if (missing.length < 200) {
        missing.push(key.replaceAll("\u0000", " | "));
      }
    }
    coverage.push({
      specId: target.specId,
      theoretical: theoretical.size,
      observed: observed.size,
      rejected: rejected.size,
      missing: missingForSpec,
    });
  }

  // Step 4: Certify public `*Options` bags.
  for (const target of optionTargets) {
    const slots = deriveOptionSlots(input.surface, target);
    const domains = domainMap(slots);
    const targetRejections: OptionRejection[] = [];
    for (const rejection of confirmedOptionRejections) {
      if (rejection.specId !== target.specId) continue;
      if (
        rejection.module !== target.module ||
        rejection.typeName !== target.typeName
      ) {
        throw new InvalidRejectionCertificateError(
          rejection,
          `option ${rejection.module}:${rejection.typeName} does not match target ${target.module}:${target.typeName}`,
        );
      }
      assertRejectionShape(rejection, input.strength, domains, new Set());
      await verifyOptionRejectionCertificate(rejection, input.verifyEmitOption);
      targetRejections.push(rejection);
    }

    if (input.strength === 2 && slots.length >= 2) {
      const flats: ReadonlyMap<string, unknown>[] = [];
      for (const obs of optionObsBySpec.get(target.specId) ?? []) {
        const flat = new Map<string, unknown>();
        flattenProps(obs.values, "", flat);
        flats.push(flat);
      }
      optionCoverage.push(
        certifyPairwiseTarget({
          specId: target.specId,
          slots,
          flats,
          rejections: targetRejections,
          missing,
        }),
      );
      continue;
    }

    const theoretical = enumerateTheoreticalTuples(
      target.specId,
      slots,
      input.strength,
    );
    const width = Math.min(input.strength, slots.length);

    const observed = new Set<string>();
    if (slots.length > 0) {
      for (const obs of optionObsBySpec.get(target.specId) ?? []) {
        const flat = new Map<string, unknown>();
        flattenProps(obs.values, "", flat);
        observedTuplesForFlat(
          target.specId,
          domains,
          flat,
          input.strength,
          width,
          observed,
        );
      }
    }

    const rejected = new Set<string>();
    for (const rejection of targetRejections) {
      for (const key of rejectedTuplesForCertificate(
        rejection,
        slots,
        input.strength,
      )) {
        rejected.add(key);
      }
    }

    let missingForSpec = 0;
    for (const key of theoretical) {
      if (observed.has(key) || rejected.has(key)) continue;
      missingForSpec += 1;
      if (missing.length < 200) {
        missing.push(key.replaceAll("\u0000", " | "));
      }
    }
    optionCoverage.push({
      specId: target.specId,
      theoretical: theoretical.size,
      observed: observed.size,
      rejected: rejected.size,
      missing: missingForSpec,
    });
  }

  const allSpecs = [...coverage, ...optionCoverage];
  const certificate: CoverageCertificate = {
    specs: coverage,
    optionSpecs: optionCoverage,
    theoretical: allSpecs.reduce((sum, item) => sum + item.theoretical, 0),
    observed: allSpecs.reduce((sum, item) => sum + item.observed, 0),
    rejected: allSpecs.reduce((sum, item) => sum + item.rejected, 0),
  };
  if (missing.length > 0) {
    throw new CoverageCertificationError(certificate, missing);
  }
  return certificate;
}
