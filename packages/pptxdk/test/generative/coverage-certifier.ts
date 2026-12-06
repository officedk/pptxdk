/**
 * Independent post-run coverage certifier.
 *
 * This module deliberately does not import `ipog.ts`, `base-templates.ts`, `boundary-values.ts` or
 * any generator state. It receives the public type surface extracted by the compiler, resolves
 * each declared target against the real `PublicObjectNode`, derives the discrete slot domains and
 * branch-scoped structural slots itself, enumerates every theoretical `t`-way tuple, reads actual
 * authored nodes from verified decks, audits single-case rejection certificates, and enforces
 * `U \ (O ∪ R) = ∅`.
 *
 * Structural scope rules (documented rather than copied from the generator):
 *
 * - A target names one declaration plus optional relative `scope` paths, a `layoutContext` for
 *   `style` objects, an optional discriminated-union `variantDiscriminator`, and optional
 *   `presencePaths` for mutually exclusive optional structures.
 * - Literal leaves, boolean scalars, and literal-only unions become discrete slots.
 * - A union whose only object member is accompanied by literals is a structural wrapper (such as
 *   `style.border` or `legend`): the certifier descends into the object instead of treating the
 *   wrapper as a slot.
 * - A union that mixes several object members with literals (such as `geometry`, `style.background`
 *   or `style.color`) contributes its literal members as one slot and does not expand the object
 *   branches, which would fabricate combinations the type system forbids.
 * - A discriminated union selects one branch when the target declares a matching
 *   `variantDiscriminator`; otherwise its discriminant property becomes one slot and branch-only
 *   properties are ignored to avoid cross-branch pseudo products.
 * - Traversal is capped at `MAX_SCOPE_DEPTH` container levels below the resolved scope root. This
 *   keeps deeply repeated palette trees (the 27 `textStyles` levels) bounded while every direct
 *   field and common nested style field is still counted.
 */
import type { BuildDiagnostic, CommonNode } from "@officedk/pptxdk";

import type {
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

/** Canonical layout roles used to keep each container context's theoretical space legal. */
export type LayoutContext =
  | "canvas"
  | "block"
  | "flex-container"
  | "grid-container"
  | "flex-item"
  | "grid-item";

export type VariantDiscriminator = {
  /** Property path of the discriminated union node, relative to the declaration props. */
  readonly path: string;
  readonly value: string;
};

export type CoverageTarget = {
  readonly specId: string;
  readonly declaration: string;
  /**
   * Property subtrees (paths relative to the declaration props) whose discrete leaves belong to
   * `U`. An omitted scope means the whole declaration props.
   */
  readonly scope?: readonly string[];
  readonly layoutContext?: LayoutContext;
  readonly variantDiscriminator?: VariantDiscriminator;
  /** Optional object fields whose absent/present state is a boolean coverage axis. */
  readonly presencePaths?: readonly string[];
  /**
   * Discrete axes whose paths are not recoverable from the normalized public type tree (for
   * example chart axes lost by the extractor's intersection merge). They are still enumerated and
   * audited as part of `U`, and the certifier validates every declared value.
   */
  readonly extraSlots?: readonly SlotDomain[];
};

export type CertifierVerifiedDeck = {
  readonly specId: string;
  readonly document: CommonNode;
};

export type CertifierRejection = {
  readonly specId: string;
  readonly declaration: string;
  readonly isolatedCaseCount: number;
  readonly diagnostics: readonly BuildDiagnostic[];
  readonly props: Readonly<Record<string, unknown>>;
  readonly variedSlots: readonly VariedSlot[];
};

export type CertifierInput = {
  readonly surface: PublicTypeSurface;
  readonly targets: readonly CoverageTarget[];
  readonly verifiedDecks: readonly CertifierVerifiedDeck[];
  readonly confirmedRejections: readonly CertifierRejection[];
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
  readonly theoretical: number;
  readonly observed: number;
  readonly rejected: number;
};

export class CoverageCertificationError extends Error {
  readonly missing: readonly string[];
  readonly coverage: CoverageCertificate;

  constructor(coverage: CoverageCertificate, missing: readonly string[]) {
    super(
      `Coverage certification failed: ${missing.length} of ${coverage.theoretical} theoretical tuples are absent from observed and confirmed-rejected sets. Missing examples:\n${missing
        .slice(0, 20)
        .join("\n")}`,
    );
    this.name = "CoverageCertificationError";
    this.missing = missing;
    this.coverage = coverage;
  }
}

export class InvalidRejectionCertificateError extends Error {
  readonly rejection: CertifierRejection;

  constructor(rejection: CertifierRejection, reason: string) {
    super(
      `Invalid rejection certificate for ${rejection.specId}: ${reason} (isolatedCaseCount=${rejection.isolatedCaseCount}, diagnostics=${rejection.diagnostics.length}, variedSlots=${rejection.variedSlots.length})`,
    );
    this.name = "InvalidRejectionCertificateError";
    this.rejection = rejection;
  }
}

export type SlotDomain = {
  readonly path: string;
  readonly values: readonly unknown[];
};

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
    "justifyContent",
    "alignItems",
    "alignContent",
    "justifyItems",
  ]),
  "flex-item": new Set(["position", "alignSelf"]),
  "grid-item": new Set(["position", "justifySelf", "alignSelf"]),
};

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

function childNodes(
  node: PublicTypeNode,
  segment: string,
): readonly PublicTypeNode[] {
  switch (node.kind) {
    case "object": {
      const field = node.properties.find(
        (property) => property.name === segment,
      );
      if (field !== undefined) return [field.type];
      if (node.indexValue !== undefined) return [node.indexValue];
      return [];
    }
    case "array":
      return /^\d+$/u.test(segment) ? [node.element] : [];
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
    throw new CoverageCertificationError(
      { specs: [], theoretical: 0, observed: 0, rejected: 0 },
      [`No public declaration props for ${JSON.stringify(declaration)}.`],
    );
  }
  return props;
}

function objectBranches(node: PublicTypeNode): readonly PublicObjectNode[] {
  if (node.kind === "object") return [node];
  if (node.kind === "union") {
    return node.members.flatMap((member) => objectBranches(member));
  }
  return [];
}

/** Narrows an explicitly requested scope root to its single object branch when needed. */
function scopeRoot(node: PublicTypeNode): PublicTypeNode {
  if (node.kind !== "union") return node;
  const objects = objectBranches(node);
  if (objects.length === 1) return objects[0]!;
  return node;
}

function literalValues(node: PublicTypeNode): readonly unknown[] {
  if (node.kind === "literal") return [node.value];
  if (node.kind !== "union") return [];
  const values: unknown[] = [];
  for (const member of node.members) {
    values.push(...literalValues(member));
  }
  return values;
}

function isBooleanScalar(node: PublicTypeNode): boolean {
  return node.kind === "scalar" && node.scalar === "boolean";
}

type DeriveState = {
  readonly slots: Map<string, unknown[]>;
  readonly presencePaths: ReadonlySet<string>;
  readonly layoutContext: LayoutContext | undefined;
  readonly variant: VariantDiscriminator | undefined;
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
      for (const field of node.properties) {
        if (field.name === "children" || field.name === "key") continue;
        if (shouldSkipLayoutProperty(state, path, field.name)) continue;
        const childPath = path === "" ? field.name : `${path}.${field.name}`;
        // Presence paths are exercised as absent/present booleans; their object internals are
        // deliberately out of scope so one structural axis cannot compete with its own children.
        if (state.presencePaths.has(childPath)) continue;
        visitNode(field.type, childPath, depth + 1, state);
      }
      return;
    }
    case "union": {
      if (
        state.variant !== undefined &&
        state.variant.path === path &&
        node.discriminantKey !== undefined
      ) {
        const branch = objectBranches(node).find((member) => {
          const field = member.properties.find(
            (property) => property.name === node.discriminantKey,
          );
          return (
            field !== undefined &&
            field.type.kind === "literal" &&
            field.type.value === state.variant!.value
          );
        });
        if (branch !== undefined) {
          visitNode(branch, path, depth, state);
          return;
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
      const objects = objectBranches(node);
      const literals = uniqueValues(literalValues(node));
      const hasBoolean = node.members.some(isBooleanScalar);
      const hasOtherStructural = node.members.some(
        (member) =>
          member.kind === "array" ||
          member.kind === "tuple" ||
          member.kind === "opaque" ||
          member.kind === "cycle",
      );
      if (objects.length === 0) {
        const hasContinuousMember = node.members.some(
          (member) => member.kind === "scalar" && member.scalar !== "boolean",
        );
        if (literals.length > 0) {
          // A lone literal next to continuous scalars (`"auto" | number | \`${number}%\``) is
          // not a discrete axis; boundary probes cover the continuous side.
          if (literals.length === 1 && hasContinuousMember) return;
          addSlot(state, path, literals);
        } else if (hasBoolean) {
          addSlot(state, path, [false, true]);
        }
        return;
      }
      const nonObjectMembers = node.members.filter(
        (member) => member.kind !== "object",
      );
      const onlyLiteralsAroundObject = nonObjectMembers.every(
        (member) =>
          member.kind === "literal" ||
          member.kind === "null" ||
          member.kind === "never",
      );
      if (
        objects.length === 1 &&
        !hasOtherStructural &&
        onlyLiteralsAroundObject
      ) {
        visitNode(objects[0]!, path, depth, state);
        return;
      }
      if (objects.length > 1 && !hasOtherStructural && literals.length < 2) {
        // Union branches that share a common object substrate (for example the two `TextStyle`
        // variants of `style`) are safe to traverse together. Branch sets that are not nested
        // (for example the chart group families) stay opaque to avoid pseudo products.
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
      }
      if (literals.length >= 2) addSlot(state, path, literals);
      return;
    }
  }
}

function isObjectNode(node: PublicTypeNode): boolean {
  return node.kind === "object" || objectBranches(node).length > 0;
}

/** Derives the discrete theoretical slots for one target from the real compiler type tree. */
export function deriveCoverageSlots(
  surface: PublicTypeSurface,
  target: CoverageTarget,
): readonly SlotDomain[] {
  const props = declarationProps(surface, target.declaration);
  const state: DeriveState = {
    slots: new Map(),
    presencePaths: new Set(target.presencePaths ?? []),
    layoutContext: target.layoutContext,
    variant: target.variantDiscriminator,
  };
  for (const presencePath of target.presencePaths ?? []) {
    const nodes = resolveDeclarationPath(props, presencePath);
    if (nodes.length === 0 || !nodes.some(isObjectNode)) {
      throw new CoverageCertificationError(
        { specs: [], theoretical: 0, observed: 0, rejected: 0 },
        [
          `Presence path ${JSON.stringify(presencePath)} does not resolve to an object on declaration ${JSON.stringify(target.declaration)} (${target.specId}).`,
        ],
      );
    }
    addSlot(state, presencePath, [false, true]);
  }
  for (const slot of target.extraSlots ?? []) {
    addSlot(state, slot.path, slot.values);
  }
  const scope = target.scope ?? [""];
  for (const scopePath of scope) {
    const nodes = resolveDeclarationPath(props, scopePath);
    if (nodes.length === 0) {
      throw new CoverageCertificationError(
        { specs: [], theoretical: 0, observed: 0, rejected: 0 },
        [
          `Coverage scope ${JSON.stringify(scopePath)} does not exist on declaration ${JSON.stringify(target.declaration)} (${target.specId}).`,
        ],
      );
    }
    for (const node of nodes) visitNode(scopeRoot(node), scopePath, 0, state);
  }
  return [...state.slots.entries()]
    .map(([path, values]) => ({ path, values: uniqueValues(values) }))
    .sort((left, right) => left.path.localeCompare(right.path));
}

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

function readPath(value: unknown, segments: readonly string[]): unknown {
  let current = value;
  for (const segment of segments) {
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

function observedTuplesForNode(
  specId: string,
  domainByPath: ReadonlyMap<string, ReadonlySet<string>>,
  flat: FlatProps,
  strength: number,
): readonly string[] {
  const assigned: (readonly [string, unknown])[] = [];
  for (const [path, value] of flat) {
    const domain = domainByPath.get(path);
    if (domain !== undefined && domain.has(canonical(value))) {
      assigned.push([path, value]);
    }
  }
  const width = Math.min(strength, assigned.length);
  if (width === 0) return [];
  const keys: string[] = [];
  for (const combination of chooseCombinations(assigned, width)) {
    keys.push(tupleKey(specId, combination));
  }
  return keys;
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

function assertRejectionCertificate(
  rejection: CertifierRejection,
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

function rejectedTuplesForCertificate(
  rejection: CertifierRejection,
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
 * Independently recomputes `U` from the compiler type surface, observes `O` from verified authored
 * decks, audits `R`, and asserts that every theoretical tuple is covered.
 */
export function certifyCoverage(input: CertifierInput): CoverageCertificate {
  if (!Number.isInteger(input.strength) || input.strength < 1) {
    throw new RangeError(`Coverage strength must be a positive integer.`);
  }
  const targetById = new Map(
    input.targets.map((target) => [target.specId, target]),
  );
  if (targetById.size !== input.targets.length) {
    throw new Error("Coverage targets contain duplicate spec ids.");
  }

  const verifiedBySpec = new Map<string, CertifierVerifiedDeck[]>();
  for (const deck of input.verifiedDecks) {
    if (!targetById.has(deck.specId)) {
      throw new Error(
        `Verified deck references unknown coverage target ${deck.specId}.`,
      );
    }
    const bucket = verifiedBySpec.get(deck.specId) ?? [];
    bucket.push(deck);
    verifiedBySpec.set(deck.specId, bucket);
  }

  const coverage: SpecCoverage[] = [];
  const missing: string[] = [];

  for (const target of input.targets) {
    const slots = deriveCoverageSlots(input.surface, target);
    if (slots.length === 0) {
      // Declarations whose public surface only exposes continuous values (Section.name,
      // MotionStep.n) are exercised by boundary probes instead of the t-way matrix.
      coverage.push({
        specId: target.specId,
        theoretical: 0,
        observed: 0,
        rejected: 0,
        missing: 0,
      });
      continue;
    }
    const domains = domainMap(slots);
    const presencePaths = new Set(target.presencePaths ?? []);
    const theoretical = enumerateTheoreticalTuples(
      target.specId,
      slots,
      input.strength,
    );

    const observed = new Set<string>();
    for (const deck of verifiedBySpec.get(target.specId) ?? []) {
      if (target.declaration === "deck") {
        for (const key of observedTuplesForNode(
          target.specId,
          domains,
          flattenDocumentNode(deck.document, target.presencePaths ?? []),
          input.strength,
        )) {
          observed.add(key);
        }
        continue;
      }
      walkDocumentNodes(deck.document, (node) => {
        if (node.type !== target.declaration) return;
        for (const key of observedTuplesForNode(
          target.specId,
          domains,
          flattenDocumentNode(node, target.presencePaths ?? []),
          input.strength,
        )) {
          observed.add(key);
        }
      });
    }
    const rejected = new Set<string>();
    for (const rejection of input.confirmedRejections) {
      if (rejection.specId !== target.specId) continue;
      if (rejection.declaration !== target.declaration) {
        throw new InvalidRejectionCertificateError(
          rejection,
          `declaration ${JSON.stringify(rejection.declaration)} does not match target declaration ${JSON.stringify(target.declaration)}`,
        );
      }
      assertRejectionCertificate(
        rejection,
        input.strength,
        domains,
        presencePaths,
      );
      for (const key of rejectedTuplesForCertificate(
        rejection,
        slots,
        input.strength,
      )) {
        rejected.add(key);
      }
    }
    if (observed.size === 0) {
      throw new CoverageCertificationError(
        {
          specs: coverage,
          theoretical: theoretical.size,
          observed: 0,
          rejected: rejected.size,
        },
        [`${target.specId} has no observed positive tuples`],
      );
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

  for (const rejection of input.confirmedRejections) {
    if (!targetById.has(rejection.specId)) {
      throw new Error(
        `Rejection certificate references unknown coverage target ${rejection.specId}.`,
      );
    }
  }

  const certificate: CoverageCertificate = {
    specs: coverage,
    theoretical: coverage.reduce((sum, item) => sum + item.theoretical, 0),
    observed: coverage.reduce((sum, item) => sum + item.observed, 0),
    rejected: coverage.reduce((sum, item) => sum + item.rejected, 0),
  };
  if (missing.length > 0) {
    throw new CoverageCertificationError(certificate, missing);
  }
  return certificate;
}
