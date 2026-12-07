import assert from "node:assert/strict";

import { BuildError, type CommonNode } from "@officedk/pptxdk";
import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";

import type { CapabilityScenario } from "../acceptance/acceptance-runner.ts";
import { expandDocument } from "../acceptance/adapters.ts";
import type {
  OpaqueHandleKind,
  PublicModuleName,
  PublicOptionSpec,
  PublicTypeNode,
  PublicTypeRoot,
} from "../public-type-extractor/extract-public-types.ts";
import {
  isCommonNodeLike,
  walkDocumentNodes,
} from "../public-type-extractor/walk-document-nodes.ts";

export type AuthorValueScenarioRegistry = Readonly<
  Record<OfficialCapabilityName, readonly CapabilityScenario[]>
>;

/**
 * One public author type value that a capability scenario must exercise.
 * `value` is the JSON rendering used in failure messages.
 */
export type AuthorValuePair = {
  readonly capability: OfficialCapabilityName;
  readonly path: string;
  readonly value: string;
};

/** One opaque handle path that needs an explicit exemption. */
export type AuthorOpaquePath = {
  readonly capability: OfficialCapabilityName;
  readonly path: string;
};

/**
 * An exemption whose validity is machine-checked. `unusable` and
 * `does-not-affect-output` target one enumerated value; `opaque` targets a
 * sealed runtime handle and must be proven by a legal value in a scenario.
 */
type AuthorValueExemptionScope = {
  /** Restricts the exemption to one capability; omitted means every capability. */
  readonly capability?: OfficialCapabilityName | undefined;
  /** Restricts the exemption to one public declaration; omitted means every declaration. */
  readonly declaration?: string | undefined;
};

export type AuthorValueExemption =
  | ({
      readonly type: "does-not-affect-output";
      readonly path: string;
      readonly value: unknown;
      readonly reason: string;
    } & AuthorValueExemptionScope)
  | ({
      readonly type: "unusable";
      readonly path: string;
      readonly value: unknown;
      readonly reason: string;
    } & AuthorValueExemptionScope)
  | ({
      readonly type: "opaque";
      readonly path: string;
      readonly reason: string;
    } & AuthorValueExemptionScope);

export type AuthorValueInvalidExemption = {
  readonly exemption: AuthorValueExemption;
  readonly message: string;
};

export type AuthorValueDocument = {
  readonly capability: OfficialCapabilityName;
  readonly scenarioId: string;
  readonly author: "jsx" | "document";
  readonly document: CommonNode;
};

export type AuthorValueVerificationSource = {
  readonly capability: OfficialCapabilityName;
  readonly scenarioId: string;
  readonly author: "jsx" | "document";
  create(): Promise<CommonNode>;
};

/**
 * One public option-bag literal value that the public options oracle must exercise.
 */
export type AuthorOptionValuePair = {
  readonly module: PublicModuleName;
  readonly typeName: string;
  readonly path: string;
  readonly value: string;
};

/** One observed public option-bag invocation produced by the public options oracle. */
export type AuthorOptionObservation = {
  readonly module: PublicModuleName;
  readonly typeName: string;
  readonly values: Readonly<Record<string, unknown>>;
};

export type AuthorValueCoverageReport = {
  /** Public type values that no registered document exercises and no exemption covers. */
  readonly missing: readonly AuthorValuePair[];
  /** Public `*Options` literal values never observed by the public options oracle. */
  readonly missingOptions: readonly AuthorOptionValuePair[];
  /** Opaque handle paths without an opaque exemption. */
  readonly unregisteredOpaque: readonly AuthorOpaquePath[];
  /** Exemption paths or path/value pairs that no longer exist in the public types. */
  readonly staleExemptions: readonly AuthorValueExemption[];
  /** Exemption entries without a non-empty reason. */
  readonly unexplainedExemptions: readonly AuthorValueExemption[];
  /** Exemptions attached to the wrong kind of path. */
  readonly invalidExemptions: readonly AuthorValueInvalidExemption[];
};

export type AuthorValueCoverageInput = {
  readonly roots: readonly PublicTypeRoot[];
  readonly documents: readonly AuthorValueDocument[];
  readonly exemptions: readonly AuthorValueExemption[];
  readonly options?: readonly PublicOptionSpec[];
  readonly optionObservations?: readonly AuthorOptionObservation[];
};

export type AuthorValueExemptionHarness = {
  /** Resolve the authored document; a typed BuildError means the value is unusable. */
  resolve(document: CommonNode): Promise<unknown>;
  /** Emit the authored document and return only package bytes. */
  emitPackage(document: CommonNode): Promise<Uint8Array>;
  /** Zip entries of an emitted package, used to compare written output. */
  readPackage(pptx: Uint8Array): ReadonlyMap<string, Uint8Array>;
};

export type AuthorValueExemptionFailure = {
  readonly exemption: AuthorValueExemption;
  readonly message: string;
};

type PathSegment =
  | { readonly kind: "key"; readonly key: string }
  | { readonly kind: "item" }
  | { readonly kind: "anyKey" }
  | { readonly kind: "rest" };

type OpaqueTarget = AuthorOpaquePath & {
  readonly declaration: string;
  readonly handle: OpaqueHandleKind;
};

type ValueDomain = {
  readonly key: string;
  /** Primary capability reported in diagnostics when this domain is missing a value. */
  readonly capability: OfficialCapabilityName;
  /** Every capability that mounts this `(root, typeId)` vocabulary. */
  readonly capabilities: ReadonlySet<OfficialCapabilityName>;
  /** Public declarations (`node.type`) that mount this `(root, typeId)` vocabulary. */
  readonly declarations: ReadonlySet<string>;
  /** Top-level property root that owns this vocabulary. Mount roots never share a domain. */
  readonly root: string;
  readonly typeId: number;
  readonly values: ReadonlySet<string>;
  readonly pathsByValue: ReadonlyMap<string, readonly string[]>;
  readonly segmentsByPath: ReadonlyMap<string, readonly PathSegment[]>;
};

type WalkedRoots = {
  readonly domains: readonly ValueDomain[];
  readonly opaque: readonly OpaqueTarget[];
};

function formatPath(segments: readonly PathSegment[]): string {
  let formatted = "";
  for (const segment of segments) {
    if (segment.kind === "item") {
      formatted += "[]";
    } else if (segment.kind === "anyKey") {
      formatted += formatted === "" ? "*" : ".*";
    } else if (segment.kind === "rest") {
      formatted += formatted === "" ? "**" : ".**";
    } else if (/^[A-Za-z_$][\w$]*$/u.test(segment.key)) {
      formatted += formatted === "" ? segment.key : `.${segment.key}`;
    } else {
      formatted += `[${JSON.stringify(segment.key)}]`;
    }
  }
  return formatted;
}

/**
 * Parses paths such as `theme`, `style.background`, `groups[]`, `axes.*.min`, or
 * `textStyles.bodyStyle["1"].list.style`.
 */
function parsePath(path: string): readonly PathSegment[] {
  if (path === "") return [];
  const segments: PathSegment[] = [];
  let index = 0;
  while (index < path.length) {
    if (path[index] === ".") {
      index += 1;
      continue;
    }
    if (path.startsWith("[]", index)) {
      segments.push({ kind: "item" });
      index += 2;
      continue;
    }
    if (path[index] === "[") {
      const close = path.indexOf("]", index + 1);
      if (close === -1) {
        segments.push({ kind: "key", key: path.slice(index) });
        break;
      }
      const inner = path.slice(index + 1, close);
      const parsed =
        inner.startsWith('"') && inner.endsWith('"')
          ? (JSON.parse(inner) as string)
          : inner;
      segments.push({ kind: "key", key: parsed });
      index = close + 1;
      continue;
    }
    let end = index;
    while (end < path.length && path[end] !== "." && path[end] !== "[") {
      end += 1;
    }
    const token = path.slice(index, end);
    if (token === "*") {
      segments.push({ kind: "anyKey" });
    } else if (token === "**") {
      segments.push({ kind: "rest" });
    } else if (token !== "") {
      segments.push({ kind: "key", key: token });
    }
    index = end;
  }
  return segments;
}

function appendKey(
  path: readonly PathSegment[],
  key: string,
): readonly PathSegment[] {
  return [...path, { kind: "key", key }];
}

function appendAnyKey(path: readonly PathSegment[]): readonly PathSegment[] {
  return [...path, { kind: "anyKey" }];
}

function appendItem(path: readonly PathSegment[]): readonly PathSegment[] {
  return [...path, { kind: "item" }];
}

/** Stable token used for value comparison and failure output. */
function canonicalValue(value: unknown): string | undefined {
  if (value === null) return "null";
  switch (typeof value) {
    case "string":
      return JSON.stringify(value);
    case "number":
      if (Number.isNaN(value)) return "NaN";
      return Object.is(value, -0) ? "-0" : String(value);
    case "boolean":
      return String(value);
    case "bigint":
      return `${value.toString()}n`;
    case "undefined":
      return "undefined";
    case "object":
    case "function":
    case "symbol":
      return undefined;
  }
  return undefined;
}

function formatExemptionValue(value: unknown): string {
  return canonicalValue(value) ?? String(value);
}

function literalCanonical(value: string | number | boolean): string {
  return canonicalValue(value)!;
}

type WalkState = {
  readonly capability: OfficialCapabilityName;
  readonly declaration: string;
  /** Top-level property root of the current traversal; independent semantic slot. */
  readonly root: string;
  readonly domains: Map<
    string,
    {
      typeId: number;
      values: Set<string>;
      pathsByValue: Map<string, Set<string>>;
      segmentsByPath: Map<string, readonly PathSegment[]>;
    }
  >;
  readonly opaque: Map<string, OpaqueTarget>;
};

function addDomainValue(
  state: WalkState,
  domainKey: string,
  typeId: number,
  path: readonly PathSegment[],
  values: readonly (string | number | boolean)[],
): void {
  let domain = state.domains.get(domainKey);
  if (domain === undefined) {
    domain = {
      typeId,
      values: new Set(),
      pathsByValue: new Map(),
      segmentsByPath: new Map(),
    };
    state.domains.set(domainKey, domain);
  }
  const pathText = formatPath(path);
  for (const raw of values) {
    const value = literalCanonical(raw);
    domain.values.add(value);
    let paths = domain.pathsByValue.get(value);
    if (paths === undefined) {
      paths = new Set();
      domain.pathsByValue.set(value, paths);
    }
    paths.add(pathText);
  }
  domain.segmentsByPath.set(pathText, path);
}

function walkPublicType(
  node: PublicTypeNode,
  path: readonly PathSegment[],
  state: WalkState,
): void {
  switch (node.kind) {
    case "union": {
      const literalValues: (string | number | boolean)[] = [];
      for (const member of node.members) {
        if (member.kind === "literal") literalValues.push(member.value);
      }
      if (literalValues.length > 0) {
        addDomainValue(
          state,
          `${state.root}\u0000u:${node.typeId}`,
          node.typeId,
          path,
          literalValues,
        );
      }
      for (const member of node.members) {
        if (member.kind === "literal") continue;
        walkPublicType(member, path, state);
      }
      return;
    }
    case "literal": {
      addDomainValue(
        state,
        `${state.root}\u0000l:${node.typeId}:${formatPath(path)}`,
        node.typeId,
        path,
        [node.value],
      );
      return;
    }
    case "object": {
      for (const property of node.properties) {
        walkPublicType(property.type, appendKey(path, property.name), state);
      }
      if (node.indexValue !== undefined) {
        walkPublicType(node.indexValue, appendAnyKey(path), state);
      }
      return;
    }
    case "array": {
      walkPublicType(node.element, appendItem(path), state);
      return;
    }
    case "tuple": {
      for (const element of node.elements) {
        walkPublicType(element.type, appendItem(path), state);
      }
      return;
    }
    case "opaque": {
      state.opaque.set(
        `${state.capability}\u0000${state.declaration}\u0000${formatPath(path)}`,
        {
          capability: state.capability,
          declaration: state.declaration,
          path: formatPath(path),
          handle: node.handle,
        },
      );
      return;
    }
    case "scalar":
    case "null":
    case "never":
    case "cycle":
      return;
  }
}

function walkRoots(roots: readonly PublicTypeRoot[]): WalkedRoots {
  const domains = new Map<string, ValueDomain>();
  const opaque = new Map<string, OpaqueTarget>();
  for (const root of roots) {
    // Each root is an independent traversal scope: shared types at other roots
    // are never skipped because an earlier root already visited them.
    const state: WalkState = {
      capability: root.capability,
      declaration: root.declaration,
      root: root.path,
      domains: new Map(),
      opaque: new Map(),
    };
    walkPublicType(root.type, parsePath(root.path), state);
    for (const [key, domain] of state.domains) {
      const existing = domains.get(key);
      if (existing === undefined) {
        domains.set(key, {
          key,
          capability: root.capability,
          capabilities: new Set([root.capability]),
          declarations: new Set([root.declaration]),
          root: root.path,
          typeId: domain.typeId,
          values: new Set(domain.values),
          pathsByValue: new Map(
            [...domain.pathsByValue].map(([value, paths]) => [
              value,
              [...paths].sort(),
            ]),
          ),
          segmentsByPath: new Map(domain.segmentsByPath),
        });
        continue;
      }
      const capabilities = new Set(existing.capabilities);
      capabilities.add(root.capability);
      const declarations = new Set(existing.declarations);
      declarations.add(root.declaration);
      const merged = {
        key,
        capability: existing.capability,
        capabilities,
        declarations,
        root: existing.root,
        typeId: existing.typeId,
        values: new Set([...existing.values, ...domain.values]),
        pathsByValue: new Map(existing.pathsByValue),
        segmentsByPath: new Map(existing.segmentsByPath),
      };
      for (const [value, paths] of domain.pathsByValue) {
        const bucket = new Set(merged.pathsByValue.get(value) ?? []);
        for (const path of paths) bucket.add(path);
        merged.pathsByValue.set(value, [...bucket].sort());
      }
      for (const [path, segments] of domain.segmentsByPath) {
        merged.segmentsByPath.set(path, segments);
      }
      domains.set(key, merged);
    }
    for (const [key, target] of state.opaque) {
      opaque.set(key, target);
    }
  }
  return {
    domains: subsumeDomains([...domains.values()]),
    opaque: [...opaque.values()],
  };
}

/**
 * Merges a shared value vocabulary reached through a wrapper alias within one
 * top-level property root when mounted on a subset of the same declarations.
 * `ThemeColor` inside a `SlideBackground` wrapper, for example, does not need
 * a second independent pass over the same scheme colors.
 *
 * Domains never merge across top-level roots (`enter`, `emphasis`, `exit`,
 * `motion`, `notesHeaderFooter`, `placeholders`, ...) and never fold a
 * declaration-specific type into a disjoint declaration's domain.
 */
function subsumeDomains(
  domains: readonly ValueDomain[],
): readonly ValueDomain[] {
  const byRoot = new Map<string, ValueDomain[]>();
  for (const domain of domains) {
    const bucket = byRoot.get(domain.root) ?? [];
    byRoot.set(domain.root, [...bucket, domain]);
  }
  const result: ValueDomain[] = [];
  for (const bucket of byRoot.values()) {
    const ordered = [...bucket].sort(
      (left, right) =>
        right.values.size - left.values.size ||
        right.declarations.size - left.declarations.size ||
        left.key.localeCompare(right.key),
    );
    const kept: ValueDomain[] = [];
    for (const domain of ordered) {
      const target = kept.find(
        (candidate) =>
          [...domain.values].every((value) => candidate.values.has(value)) &&
          [...domain.declarations].every((declaration) =>
            candidate.declarations.has(declaration),
          ),
      );
      if (target === undefined) {
        kept.push(domain);
        continue;
      }
      const pathsByValue = new Map(target.pathsByValue);
      for (const [value, paths] of domain.pathsByValue) {
        const bucketPaths = new Set(pathsByValue.get(value) ?? []);
        for (const path of paths) bucketPaths.add(path);
        pathsByValue.set(value, [...bucketPaths].sort());
      }
      const segmentsByPath = new Map(target.segmentsByPath);
      for (const [path, segments] of domain.segmentsByPath) {
        segmentsByPath.set(path, segments);
      }
      const capabilities = new Set([
        ...target.capabilities,
        ...domain.capabilities,
      ]);
      kept[kept.indexOf(target)] = {
        ...target,
        capabilities,
        pathsByValue,
        segmentsByPath,
      };
    }
    result.push(...kept);
  }
  return result;
}

function comparePairs(left: AuthorValuePair, right: AuthorValuePair): number {
  return (
    left.capability.localeCompare(right.capability) ||
    left.path.localeCompare(right.path) ||
    left.value.localeCompare(right.value)
  );
}

/** Enumerates every sealed runtime handle path reachable from the public type roots. */
export function enumerateAuthorOpaquePaths(
  roots: readonly PublicTypeRoot[],
): readonly AuthorOpaquePath[] {
  return walkRoots(roots)
    .opaque.map(({ capability, path }) => ({ capability, path }))
    .sort(
      (left, right) =>
        left.capability.localeCompare(right.capability) ||
        left.path.localeCompare(right.path),
    );
}

/** Enumerates every literal value reachable from the public type roots. */
export function enumerateAuthorValueValues(
  roots: readonly PublicTypeRoot[],
): readonly AuthorValuePair[] {
  const pairs = new Map<string, AuthorValuePair>();
  for (const domain of walkRoots(roots).domains) {
    for (const capability of domain.capabilities) {
      for (const [value, paths] of domain.pathsByValue) {
        for (const path of paths) {
          const pair = {
            capability,
            path,
            value,
          };
          pairs.set(
            `${pair.capability}\u0000${pair.path}\u0000${pair.value}`,
            pair,
          );
        }
      }
    }
  }
  return [...pairs.values()].sort(comparePairs);
}

function isTraversable(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

type ActualTarget = {
  readonly declaration: string;
  readonly segments: readonly PathSegment[];
  readonly value: unknown;
  readonly canonical: string | undefined;
};

type AccessorCache = WeakMap<object, Map<string, unknown>>;

/**
 * Reads an own property while memoizing getter results per object identity.
 * Sealed font faces expose `data` as a copying getter; caching once per face prevents walking
 * thousands of nodes that share one `Font` handle from duplicating gigabytes of font bytes.
 */
function readOwnPropertyCached(
  record: Record<string, unknown>,
  key: string,
  accessorCache: AccessorCache,
): unknown {
  const descriptor = Object.getOwnPropertyDescriptor(record, key);
  if (descriptor !== undefined && descriptor.get !== undefined) {
    let cachedByKey = accessorCache.get(record);
    if (cachedByKey === undefined) {
      cachedByKey = new Map();
      accessorCache.set(record, cachedByKey);
    }
    if (cachedByKey.has(key)) return cachedByKey.get(key);
    const value = record[key];
    cachedByKey.set(key, value);
    return value;
  }
  return record[key];
}

function collectActualTargets(
  declaration: string,
  value: unknown,
  path: readonly PathSegment[],
  values: ActualTarget[],
  stack: Set<unknown>,
  accessorCache: AccessorCache,
  includeNonCanonical: boolean,
): void {
  const canonical = canonicalValue(value);
  if (includeNonCanonical || canonical !== undefined) {
    values.push({ declaration, segments: path, value, canonical });
  }
  if (
    typeof value === "string" ||
    typeof value === "number" ||
    typeof value === "boolean" ||
    typeof value === "bigint" ||
    value === null
  ) {
    return;
  }
  if (
    value instanceof Uint8Array ||
    value instanceof ArrayBuffer ||
    value instanceof Date ||
    typeof value === "function"
  ) {
    return;
  }
  if (Array.isArray(value)) {
    if (stack.has(value)) return;
    stack.add(value);
    try {
      for (const item of value) {
        collectActualTargets(
          declaration,
          item,
          appendItem(path),
          values,
          stack,
          accessorCache,
          includeNonCanonical,
        );
      }
    } finally {
      stack.delete(value);
    }
    return;
  }
  if (!isTraversable(value)) return;
  if (stack.has(value)) return;
  stack.add(value);
  try {
    for (const key of Object.keys(value)) {
      const item = readOwnPropertyCached(value, key, accessorCache);
      collectActualTargets(
        declaration,
        item,
        appendKey(path, key),
        values,
        stack,
        accessorCache,
        includeNonCanonical,
      );
    }
  } finally {
    stack.delete(value);
  }
}

type DocumentValues = {
  readonly canonicalByValue: ReadonlyMap<string, readonly ActualTarget[]>;
  readonly all: readonly ActualTarget[];
};

/**
 * Collects observed declaration values across the union of validated generative decks and semantic
 * capability scenarios. Each observation keeps its exact mounting declaration (`node.type`) and
 * property path so domains only match declarations that genuinely expose that root.
 */
function collectDocumentValues(
  documents: readonly AuthorValueDocument[],
  options: { readonly includeNonCanonical?: boolean } = {},
): DocumentValues {
  const includeNonCanonical = options.includeNonCanonical ?? true;
  const accessorCache: AccessorCache = new WeakMap();
  const values: ActualTarget[] = [];
  for (const document of documents) {
    walkDocumentNodes(document.document, (node) => {
      collectActualTargets(
        node.type,
        node.props,
        [],
        values,
        new Set(),
        accessorCache,
        includeNonCanonical,
      );
    });
  }
  const byValue = new Map<string, ActualTarget[]>();
  for (const value of values) {
    if (value.canonical === undefined) continue;
    const bucket = byValue.get(value.canonical);
    if (bucket === undefined) byValue.set(value.canonical, [value]);
    else bucket.push(value);
  }
  return {
    canonicalByValue: byValue,
    all: values,
  };
}

function compareOptionPairs(
  left: AuthorOptionValuePair,
  right: AuthorOptionValuePair,
): number {
  return (
    left.module.localeCompare(right.module) ||
    left.typeName.localeCompare(right.typeName) ||
    left.path.localeCompare(right.path) ||
    left.value.localeCompare(right.value)
  );
}

function analyzeOptionCoverage(
  options: readonly PublicOptionSpec[] | undefined,
  observations: readonly AuthorOptionObservation[] | undefined,
): readonly AuthorOptionValuePair[] {
  if (options === undefined || options.length === 0) return [];
  const accessorCache: AccessorCache = new WeakMap();
  const observedByOption = new Map<string, Map<string, ActualTarget[]>>();
  for (const observation of observations ?? []) {
    const ownerKey = `${observation.module}:${observation.typeName}`;
    const targets: ActualTarget[] = [];
    collectActualTargets(
      ownerKey,
      observation.values,
      [],
      targets,
      new Set(),
      accessorCache,
      false,
    );
    let byValue = observedByOption.get(ownerKey);
    if (byValue === undefined) {
      byValue = new Map();
      observedByOption.set(ownerKey, byValue);
    }
    for (const target of targets) {
      if (target.canonical === undefined) continue;
      const bucket = byValue.get(target.canonical);
      if (bucket === undefined) byValue.set(target.canonical, [target]);
      else bucket.push(target);
    }
  }

  const missing: AuthorOptionValuePair[] = [];
  for (const option of options) {
    const ownerKey = `${option.module}:${option.typeName}`;
    const state: WalkState = {
      capability: "masters",
      declaration: ownerKey,
      root: ownerKey,
      domains: new Map(),
      opaque: new Map(),
    };
    walkPublicType(option.type, [], state);
    const byValue = observedByOption.get(ownerKey);
    for (const domain of state.domains.values()) {
      for (const value of [...domain.values].sort()) {
        const paths = [...(domain.pathsByValue.get(value) ?? [])].sort();
        const candidates = byValue?.get(value) ?? [];
        const covered = paths.some((path) => {
          const segments = domain.segmentsByPath.get(path) ?? parsePath(path);
          return candidates.some((candidate) =>
            matchesPath(segments, candidate.segments),
          );
        });
        if (!covered && paths[0] !== undefined) {
          missing.push({
            module: option.module,
            typeName: option.typeName,
            path: paths[0],
            value,
          });
        }
      }
    }
  }
  return missing.sort(compareOptionPairs);
}

function matchesPath(
  pattern: readonly PathSegment[],
  actual: readonly PathSegment[],
): boolean {
  if (pattern.length === 0) return actual.length === 0;
  const [expected, ...rest] = pattern;
  if (expected === undefined) return actual.length === 0;
  if (expected.kind === "rest") {
    if (rest.length === 0) return true;
    for (let count = 0; count <= actual.length; count += 1) {
      if (matchesPath(rest, actual.slice(count))) return true;
    }
    return false;
  }
  const [found, ...actualRest] = actual;
  if (found === undefined) return false;
  if (expected.kind === "item") {
    if (found.kind !== "item") return false;
  } else if (expected.kind === "anyKey") {
    if (found.kind !== "key" && found.kind !== "anyKey") return false;
  } else if (found.kind !== "key" || found.key !== expected.key) {
    return false;
  }
  return matchesPath(rest, actualRest);
}

function describeExemption(exemption: AuthorValueExemption): string {
  const scope = [
    exemption.capability === undefined
      ? undefined
      : `capability ${exemption.capability}`,
    exemption.declaration === undefined
      ? undefined
      : `declaration ${exemption.declaration}`,
  ]
    .filter((part) => part !== undefined)
    .join(", ");
  const scopeText = scope === "" ? "" : ` in ${scope}`;
  return exemption.type === "opaque"
    ? `opaque exemption ${JSON.stringify(exemption.path)}${scopeText}`
    : `${exemption.type} exemption ${JSON.stringify(exemption.path)} = ${formatExemptionValue(exemption.value)}${scopeText}`;
}

function valuePaths(domain: ValueDomain, value: string): readonly string[] {
  return domain.pathsByValue.get(value) ?? [];
}

/**
 * Compares public type values (and optional public `*Options` bags) against the union of
 * validated generative decks and semantic capability scenarios. Exemptions remove one specific
 * value at one specific path; a shared type never loses its coverage requirement at other roots
 * or unexempted mounting declarations.
 */
export function analyzeAuthorValueCoverage(
  input: AuthorValueCoverageInput,
): AuthorValueCoverageReport {
  const walked = walkRoots(input.roots);
  const actual = collectDocumentValues(input.documents, {
    includeNonCanonical: false,
  });
  const opaquePaths = new Set(walked.opaque.map((target) => target.path));
  const exemptedDeclarationsByPath = new Map<string, Set<string>>();
  const exemptedOpaque: AuthorValueExemption[] = [];
  const staleExemptions: AuthorValueExemption[] = [];
  const unexplainedExemptions: AuthorValueExemption[] = [];
  const invalidExemptions: AuthorValueInvalidExemption[] = [];

  for (const exemption of input.exemptions) {
    if (exemption.reason.trim() === "") unexplainedExemptions.push(exemption);
    if (exemption.type === "opaque") {
      const opaqueTargets = walked.opaque.filter((target) =>
        exemptionMatchesScope(exemption, target),
      );
      if (opaqueOccurrenceMatches(opaqueTargets, exemption.path)) {
        exemptedOpaque.push(exemption);
        continue;
      }
      if (valuePathExists(walked.domains, exemption.path, exemption)) {
        invalidExemptions.push({
          exemption,
          message:
            "An opaque exemption must target a sealed runtime handle, not an enumerated value path.",
        });
      } else {
        staleExemptions.push(exemption);
      }
      continue;
    }
    const value = canonicalValue(exemption.value);
    if (value === undefined) {
      invalidExemptions.push({
        exemption,
        message: "A value exemption must use a scalar enum or literal value.",
      });
      continue;
    }
    if (opaquePaths.has(exemption.path)) {
      invalidExemptions.push({
        exemption,
        message:
          "An enumerated value exemption cannot target an opaque handle; use an opaque exemption.",
      });
      continue;
    }
    let matched = false;
    for (const domain of walked.domains) {
      if (
        (exemption.capability !== undefined &&
          !domain.capabilities.has(exemption.capability)) ||
        (exemption.declaration !== undefined &&
          !domain.declarations.has(exemption.declaration))
      ) {
        continue;
      }
      if (!valuePaths(domain, value).includes(exemption.path)) continue;
      matched = true;
      const key = `${domain.key}\u0000${value}\u0000${exemption.path}`;
      const declarations =
        exemptedDeclarationsByPath.get(key) ?? new Set<string>();
      if (exemption.declaration === undefined) {
        for (const declaration of domain.declarations) {
          declarations.add(declaration);
        }
      } else {
        declarations.add(exemption.declaration);
      }
      exemptedDeclarationsByPath.set(key, declarations);
    }
    if (!matched) staleExemptions.push(exemption);
  }

  const missing: AuthorValuePair[] = [];
  for (const domain of walked.domains) {
    for (const value of [...domain.values].sort()) {
      const remaining = valuePaths(domain, value).filter((path) => {
        const exemptedDeclarations = exemptedDeclarationsByPath.get(
          `${domain.key}\u0000${value}\u0000${path}`,
        );
        if (exemptedDeclarations === undefined) return true;
        return ![...domain.declarations].every((declaration) =>
          exemptedDeclarations.has(declaration),
        );
      });
      if (remaining.length === 0) continue;
      const candidates = actual.canonicalByValue.get(value) ?? [];
      const covered = remaining.some((path) => {
        const segments = domain.segmentsByPath.get(path) ?? parsePath(path);
        return candidates.some(
          (candidate) =>
            domain.declarations.has(candidate.declaration) &&
            matchesPath(segments, candidate.segments),
        );
      });
      if (!covered) {
        missing.push({
          capability: domain.capability,
          path: remaining[0]!,
          value,
        });
      }
    }
  }

  const missingOptions = analyzeOptionCoverage(
    input.options,
    input.optionObservations,
  );

  const unregisteredOpaque: AuthorOpaquePath[] = walked.opaque
    .filter(
      (entry) =>
        !exemptedOpaque.some(
          (exemption) =>
            matchesPath(parsePath(exemption.path), parsePath(entry.path)) &&
            (exemption.capability === undefined ||
              exemption.capability === entry.capability) &&
            (exemption.declaration === undefined ||
              exemption.declaration === entry.declaration),
        ),
    )
    .map(({ capability, path }) => ({ capability, path }))
    .sort(
      (left, right) =>
        left.capability.localeCompare(right.capability) ||
        left.path.localeCompare(right.path),
    );

  return {
    missing: dedupePairs(missing).sort(comparePairs),
    missingOptions,
    unregisteredOpaque,
    staleExemptions: dedupeExemptions(staleExemptions).sort(compareExemptions),
    unexplainedExemptions: dedupeExemptions(unexplainedExemptions).sort(
      compareExemptions,
    ),
    invalidExemptions: dedupeInvalid(invalidExemptions),
  };
}

function valuePathExists(
  domains: readonly ValueDomain[],
  path: string,
  scope: AuthorValueExemptionScope,
): boolean {
  return domains.some(
    (domain) =>
      (scope.capability === undefined ||
        domain.capabilities.has(scope.capability)) &&
      (scope.declaration === undefined ||
        domain.declarations.has(scope.declaration)) &&
      domain.segmentsByPath.has(path),
  );
}

function exemptionMatchesScope(
  exemption: AuthorValueExemptionScope,
  target: {
    readonly capability: OfficialCapabilityName;
    readonly declaration: string;
  },
): boolean {
  return (
    (exemption.capability === undefined ||
      exemption.capability === target.capability) &&
    (exemption.declaration === undefined ||
      exemption.declaration === target.declaration)
  );
}

function opaqueOccurrenceMatches(
  opaque: readonly OpaqueTarget[],
  path: string,
): boolean {
  const pattern = parsePath(path);
  return opaque.some((target) => matchesPath(pattern, parsePath(target.path)));
}

function dedupePairs(pairs: readonly AuthorValuePair[]): AuthorValuePair[] {
  const seen = new Set<string>();
  const result: AuthorValuePair[] = [];
  for (const pair of pairs) {
    const key = `${pair.capability}\u0000${pair.path}\u0000${pair.value}`;
    if (seen.has(key)) continue;
    seen.add(key);
    result.push(pair);
  }
  return result;
}

function compareExemptions(
  left: AuthorValueExemption,
  right: AuthorValueExemption,
): number {
  return describeExemption(left).localeCompare(describeExemption(right));
}

function dedupeExemptions(
  exemptions: readonly AuthorValueExemption[],
): AuthorValueExemption[] {
  const seen = new Set<string>();
  const result: AuthorValueExemption[] = [];
  for (const exemption of exemptions) {
    const key = describeExemption(exemption);
    if (seen.has(key)) continue;
    seen.add(key);
    result.push(exemption);
  }
  return result;
}

function dedupeInvalid(
  entries: readonly AuthorValueInvalidExemption[],
): AuthorValueInvalidExemption[] {
  const seen = new Set<string>();
  const result: AuthorValueInvalidExemption[] = [];
  for (const entry of entries) {
    const key = `${describeExemption(entry.exemption)}\u0000${entry.message}`;
    if (seen.has(key)) continue;
    seen.add(key);
    result.push(entry);
  }
  return result.sort((left, right) =>
    describeExemption(left.exemption).localeCompare(
      describeExemption(right.exemption),
    ),
  );
}

function hasCoverageFailures(report: AuthorValueCoverageReport): boolean {
  return (
    report.missing.length > 0 ||
    report.missingOptions.length > 0 ||
    report.unregisteredOpaque.length > 0 ||
    report.staleExemptions.length > 0 ||
    report.unexplainedExemptions.length > 0 ||
    report.invalidExemptions.length > 0
  );
}

function formatCoverageFailures(report: AuthorValueCoverageReport): string {
  const lines: string[] = ["Author value coverage failed."];
  for (const entry of report.missing) {
    lines.push(
      `- missing value: capability ${JSON.stringify(entry.capability)} path ${JSON.stringify(entry.path)} value ${entry.value} is never authored by a registered capability scenario or validated generative deck`,
    );
  }
  for (const entry of report.missingOptions) {
    lines.push(
      `- missing option value: ${entry.module}:${entry.typeName} path ${JSON.stringify(entry.path)} value ${entry.value} is never observed by the public options oracle`,
    );
  }
  for (const entry of report.unregisteredOpaque) {
    lines.push(
      `- opaque handle: capability ${JSON.stringify(entry.capability)} path ${JSON.stringify(entry.path)} needs an opaque exemption`,
    );
  }
  for (const entry of report.staleExemptions) {
    lines.push(
      `- stale exemption: ${describeExemption(entry)} no longer exists in the public author types`,
    );
  }
  for (const entry of report.unexplainedExemptions) {
    lines.push(
      `- unexplained exemption: ${describeExemption(entry)} must state a reason`,
    );
  }
  for (const entry of report.invalidExemptions) {
    lines.push(
      `- invalid exemption: ${describeExemption(entry.exemption)}: ${entry.message}`,
    );
  }
  return lines.join("\n");
}

/** Throws one consolidated, actionable failure listing every coverage gap. */
export function assertAuthorValueCoverage(
  input: AuthorValueCoverageInput,
): void {
  const report = analyzeAuthorValueCoverage(input);
  assert.equal(
    hasCoverageFailures(report),
    false,
    formatCoverageFailures(report),
  );
}

type ConcreteStep = string | number;

type InjectionCandidate = {
  readonly node: CommonNode;
  readonly parentSteps: readonly ConcreteStep[];
  readonly key: string;
};

function isRecordLike(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/**
 * Resolves a concrete `(key | arrayIndex)[]` path to the first live parent object matching
 * `segments`. Array and record wildcards search all elements/keys instead of stopping at index 0.
 */
function resolveParentPath(
  value: unknown,
  segments: readonly PathSegment[],
): readonly ConcreteStep[] | undefined {
  if (segments.length === 0) return isRecordLike(value) ? [] : undefined;
  const [segment, ...rest] = segments;
  if (segment === undefined) return isRecordLike(value) ? [] : undefined;
  if (segment.kind === "key") {
    if (!isRecordLike(value) || !(segment.key in value)) return undefined;
    const tail = resolveParentPath(value[segment.key], rest);
    return tail === undefined ? undefined : [segment.key, ...tail];
  }
  if (segment.kind === "item") {
    if (!Array.isArray(value)) return undefined;
    for (let index = 0; index < value.length; index += 1) {
      const tail = resolveParentPath(value[index], rest);
      if (tail !== undefined) return [index, ...tail];
    }
    return undefined;
  }
  if (!isRecordLike(value)) return undefined;
  for (const key of Object.keys(value)) {
    const tail = resolveParentPath(value[key], rest);
    if (tail !== undefined) return [key, ...tail];
  }
  return undefined;
}

function findInjectionCandidates(
  document: CommonNode,
  path: readonly PathSegment[],
): readonly InjectionCandidate[] {
  const parent = path.slice(0, -1);
  const key = path.at(-1);
  if (key?.kind !== "key") return [];
  const candidates: InjectionCandidate[] = [];
  walkDocumentNodes(document, (node) => {
    const parentSteps = resolveParentPath(node.props, parent);
    if (parentSteps !== undefined) {
      candidates.push({ node, parentSteps, key: key.key });
    }
  });
  return candidates;
}

function injectAtConcretePath(
  value: unknown,
  steps: readonly ConcreteStep[],
  key: string,
  injected: unknown,
): unknown {
  if (steps.length === 0) {
    if (!isRecordLike(value)) return { [key]: injected };
    return { ...value, [key]: injected };
  }
  const [step, ...rest] = steps;
  if (step === undefined) return value;
  if (typeof step === "number") {
    if (!Array.isArray(value) || step < 0 || step >= value.length) {
      throw new Error(`Cannot traverse array index ${step}.`);
    }
    const copy = [...value];
    copy[step] = injectAtConcretePath(copy[step], rest, key, injected);
    return copy;
  }
  if (!isRecordLike(value)) {
    throw new Error(`Cannot traverse ${JSON.stringify(step)}.`);
  }
  return {
    ...value,
    [step]: injectAtConcretePath(value[step], rest, key, injected),
  };
}

function injectValue(candidate: InjectionCandidate, value: unknown): void {
  const first = candidate.parentSteps[0];
  if (first === undefined) {
    candidate.node.set({ [candidate.key]: value });
    return;
  }
  if (typeof first !== "string") {
    throw new Error("Cannot inject a value without a root property.");
  }
  const nextValue = injectAtConcretePath(
    candidate.node.props[first],
    candidate.parentSteps.slice(1),
    candidate.key,
    value,
  );
  if (first === "style") {
    candidate.node.style(nextValue as never);
    return;
  }
  if (first === "children") {
    throw new Error("Cannot inject a child node value.");
  }
  candidate.node.set({ [first]: nextValue });
}

/**
 * Injects one value into a node and returns an undo callback that restores the exact prior
 * top-level property or style field. Mutating and restoring one freshly built document per
 * `(scenarioId, author)` lets `verifyUnusable` test every candidate through real `resolve`
 * without re-running React expansion tens of thousands of times.
 */
function injectValueWithRestore(
  node: CommonNode,
  originalProps: Readonly<Record<string, unknown>>,
  parentSteps: readonly ConcreteStep[],
  key: string,
  value: unknown,
): () => void {
  const first = parentSteps[0];
  if (first === undefined) {
    const previous = originalProps[key];
    node.set({ [key]: value });
    return () => {
      node.set({ [key]: previous });
    };
  }
  if (typeof first !== "string") {
    throw new Error("Cannot inject a value without a root property.");
  }
  if (first === "children") {
    throw new Error("Cannot inject a child node value.");
  }
  if (first === "style") {
    const originalStyle = originalProps["style"];
    const styleRecord = isRecordLike(originalStyle) ? originalStyle : {};
    const rest = parentSteps.slice(1);
    if (rest.length === 0) {
      const previous = styleRecord[key];
      node.style({ [key]: value });
      return () => {
        node.style({ [key]: previous });
      };
    }
    const styleKey = rest[0];
    if (typeof styleKey === "string") {
      const previous = styleRecord[styleKey];
      const nextNested = injectAtConcretePath(
        previous,
        rest.slice(1),
        key,
        value,
      );
      node.style({ [styleKey]: nextNested });
      return () => {
        node.style({ [styleKey]: previous });
      };
    }
    const nextStyle = injectAtConcretePath(originalStyle, rest, key, value);
    node.style(nextStyle as never);
    return () => {
      node.style(styleRecord);
    };
  }
  const previous = originalProps[first];
  const nextValue = injectAtConcretePath(
    previous,
    parentSteps.slice(1),
    key,
    value,
  );
  node.set({ [first]: nextValue });
  return () => {
    node.set({ [first]: previous });
  };
}

function samePackage(
  left: ReadonlyMap<string, Uint8Array>,
  right: ReadonlyMap<string, Uint8Array>,
): boolean {
  if (left.size !== right.size) return false;
  for (const [name, bytes] of left) {
    const other = right.get(name);
    if (other === undefined || other.byteLength !== bytes.byteLength)
      return false;
    for (let index = 0; index < bytes.length; index += 1) {
      if (bytes[index] !== other[index]) return false;
    }
  }
  return true;
}

function packageDiff(
  left: ReadonlyMap<string, Uint8Array>,
  right: ReadonlyMap<string, Uint8Array>,
): string {
  const names = new Set([...left.keys(), ...right.keys()]);
  const differences: string[] = [];
  for (const name of [...names].sort()) {
    const a = left.get(name);
    const b = right.get(name);
    if (a === undefined) differences.push(`+${name}`);
    else if (b === undefined) differences.push(`-${name}`);
    else if (a.byteLength !== b.byteLength)
      differences.push(`${name} size ${a.byteLength} != ${b.byteLength}`);
    else if (!samePackage(new Map([[name, a]]), new Map([[name, b]])))
      differences.push(`${name} bytes differ`);
  }
  return differences.slice(0, 5).join(", ");
}

async function createSourceDocument(
  source: AuthorValueVerificationSource,
): Promise<CommonNode> {
  return source.create();
}

type UniqueVerificationSource = {
  readonly source: AuthorValueVerificationSource;
  readonly capabilities: ReadonlySet<OfficialCapabilityName>;
};

/**
 * Deduplicates shared scenarios across capabilities by `(scenarioId, author)` while keeping
 * every capability scope attached to that source. Unscoped exemptions test each unique
 * `(scenarioId, author)` once; capability-scoped exemptions still match every capability that
 * registered the scenario.
 */
function deduplicateVerificationSources(
  sources: readonly AuthorValueVerificationSource[],
): readonly UniqueVerificationSource[] {
  const byKey = new Map<
    string,
    {
      readonly source: AuthorValueVerificationSource;
      readonly capabilities: Set<OfficialCapabilityName>;
    }
  >();
  for (const source of sources) {
    const key = `${source.scenarioId}\u0000${source.author}`;
    const existing = byKey.get(key);
    if (existing === undefined) {
      byKey.set(key, {
        source,
        capabilities: new Set([source.capability]),
      });
    } else {
      existing.capabilities.add(source.capability);
    }
  }
  return [...byKey.values()];
}

const motionEffectRootKeys = new Set([
  "enter",
  "emphasis",
  "exit",
  "startAt",
  "publishStart",
  "publishEnd",
]);

function isMotionEffectPath(path: readonly PathSegment[]): boolean {
  const first = path[0];
  return first?.kind === "key" && motionEffectRootKeys.has(first.key);
}

type ParentLayoutMode = "block" | "flex" | "grid";

const requiredParentLayoutModes: readonly ParentLayoutMode[] = [
  "block",
  "flex",
  "grid",
];

const layoutContainerTypes: ReadonlySet<string> = new Set([
  "slide",
  "box",
  "group",
]);

const transparentMotionWrapperTypes: ReadonlySet<string> = new Set([
  "motion-scope",
  "motion-step",
]);

const containerModeSpecificStyleKeys = [
  "display",
  "flexDirection",
  "flexWrap",
  "justifyContent",
  "alignItems",
  "alignContent",
  "justifyItems",
  "gridTemplateColumns",
  "gridTemplateRows",
  "gridAutoRows",
  "gap",
  "rowGap",
  "columnGap",
] as const;

function isStyleOrPositioningPath(path: readonly PathSegment[]): boolean {
  return path.some(
    (segment) => segment.kind === "key" && segment.key === "style",
  );
}

function findLayoutParent(node: CommonNode): CommonNode | undefined {
  let parent = node.parent;
  while (
    parent !== undefined &&
    transparentMotionWrapperTypes.has(parent.type)
  ) {
    parent = parent.parent;
  }
  if (parent !== undefined && layoutContainerTypes.has(parent.type)) {
    return parent;
  }
  return undefined;
}

function readContainerLayoutMode(container: CommonNode): ParentLayoutMode {
  const style = container.props["style"];
  if (isRecordLike(style)) {
    if (style["display"] === "flex") return "flex";
    if (style["display"] === "grid") return "grid";
  }
  return "block";
}

function switchContainerLayoutMode(
  container: CommonNode,
  mode: ParentLayoutMode,
): () => void {
  const originalStyle = container.props["style"];
  const styleRecord = isRecordLike(originalStyle) ? originalStyle : {};
  const patch: Record<string, unknown> = {};
  for (const key of containerModeSpecificStyleKeys) {
    patch[key] = undefined;
  }
  patch["display"] = mode;
  if (mode === "grid") {
    patch["gridTemplateColumns"] = "1fr";
  }
  container.style(patch);
  return () => {
    const restorePatch: Record<string, unknown> = {};
    for (const key of containerModeSpecificStyleKeys) {
      restorePatch[key] = Object.hasOwn(styleRecord, key)
        ? styleRecord[key]
        : undefined;
    }
    container.style(restorePatch);
  };
}

type ScannedNode = {
  readonly node: CommonNode;
  props: Readonly<Record<string, unknown>> | undefined;
};

function getScannedNodeProps(
  entry: ScannedNode,
): Readonly<Record<string, unknown>> {
  if (entry.props === undefined) {
    entry.props = entry.node.props;
  }
  return entry.props;
}

type UnusableExemptionState = {
  readonly index: number;
  readonly exemption: Extract<AuthorValueExemption, { type: "unusable" }>;
  readonly parent: readonly PathSegment[];
  /** Absent when the exemption targets an array item or record wildcard instead of a named key. */
  readonly leafKey: string | undefined;
  readonly isStylePath: boolean;
  injectedCount: number;
  rejectedByBuildErrorCount: number;
  hasLayoutParent: boolean;
  readonly testedParentModes: Set<ParentLayoutMode>;
  readonly acceptedSites: string[];
  lastUnexpectedError: unknown;
};

/** A tracked exemption with a named leaf key that can be injected at real candidate sites. */
type InjectableUnusableExemptionState = UnusableExemptionState & {
  readonly leafKey: string;
};

type UnusableCandidateGroup = {
  readonly parentKey: string;
  readonly parent: readonly PathSegment[];
  readonly declaration: string | undefined;
  readonly isMotionRoot: boolean;
  readonly isStylePath: boolean;
  readonly layoutParentSourceIndices: Set<number>;
  readonly items: InjectableUnusableExemptionState[];
};

/**
 * Temporarily moves a direct deck slide containing `targetNode` to the front of the slide list so
 * `resolve` reaches the injected slide immediately instead of resolving unrelated earlier slides on
 * every exemption check. All slides, masters, layouts, and ids remain intact in the deck.
 */
function prioritizeTargetSlide(
  document: CommonNode,
  targetNode: CommonNode,
): () => void {
  if (document.type !== "deck") return () => {};
  let slideNode: CommonNode | undefined = targetNode;
  while (slideNode !== undefined && slideNode.parent !== document) {
    slideNode = slideNode.parent;
  }
  if (slideNode === undefined || slideNode.type !== "slide") return () => {};
  const deckChildren = document.children;
  const firstSlide = deckChildren.find(
    (child): child is CommonNode =>
      isCommonNodeLike(child) && child.type === "slide",
  );
  if (firstSlide === undefined || firstSlide === slideNode) return () => {};
  const currentIndex = deckChildren.indexOf(slideNode);
  if (currentIndex === -1) return () => {};
  const nextSibling = deckChildren
    .slice(currentIndex + 1)
    .find((child): child is CommonNode => isCommonNodeLike(child));
  (
    slideNode as unknown as {
      moveTo(parent: CommonNode, before?: CommonNode): unknown;
    }
  ).moveTo(document, firstSlide);
  return () => {
    (
      slideNode as unknown as {
        moveTo(parent: CommonNode, before?: CommonNode): unknown;
      }
    ).moveTo(document, nextSibling);
  };
}

async function verifyUnusableExemptions(
  exemptions: readonly {
    readonly index: number;
    readonly exemption: Extract<AuthorValueExemption, { type: "unusable" }>;
    readonly path: readonly PathSegment[];
  }[],
  uniqueSources: readonly UniqueVerificationSource[],
  harness: AuthorValueExemptionHarness,
): Promise<ReadonlyMap<number, AuthorValueExemptionFailure>> {
  const failures = new Map<number, AuthorValueExemptionFailure>();
  if (exemptions.length === 0) return failures;

  const states: UnusableExemptionState[] = [];
  const groupsByKey = new Map<string, UnusableCandidateGroup>();
  for (const entry of exemptions) {
    const leaf = entry.path.at(-1);
    const leafKey = leaf?.kind === "key" ? leaf.key : undefined;
    const parent = leafKey === undefined ? entry.path : entry.path.slice(0, -1);
    const parentKey = formatPath(parent);
    const isMotionRoot = isMotionEffectPath(entry.path);
    const isStylePath = isStyleOrPositioningPath(entry.path);
    const baseState = {
      index: entry.index,
      exemption: entry.exemption,
      parent,
      isStylePath,
      injectedCount: 0,
      rejectedByBuildErrorCount: 0,
      hasLayoutParent: false,
      testedParentModes: new Set<ParentLayoutMode>(),
      acceptedSites: [] as string[],
      lastUnexpectedError: undefined,
    };
    // Array-item and record-wildcard leaves have no named key to inject; they stay tracked as
    // zero-injection states so an untestable exemption fails red instead of passing vacuously.
    if (leafKey === undefined) {
      states.push({ ...baseState, leafKey: undefined });
      continue;
    }
    const state: InjectableUnusableExemptionState = { ...baseState, leafKey };
    states.push(state);
    const groupKey = `${parentKey}\u0000${entry.exemption.declaration ?? "*"}\u0000${isMotionRoot ? "1" : "0"}\u0000${isStylePath ? "1" : "0"}`;
    let group = groupsByKey.get(groupKey);
    if (group === undefined) {
      group = {
        parentKey,
        parent,
        declaration: entry.exemption.declaration,
        isMotionRoot,
        isStylePath,
        layoutParentSourceIndices: new Set(),
        items: [],
      };
      groupsByKey.set(groupKey, group);
    }
    group.items.push(state);
  }
  const groups = [...groupsByKey.values()];

  for (
    let sourceIndex = 0;
    sourceIndex < uniqueSources.length;
    sourceIndex += 1
  ) {
    const unique = uniqueSources[sourceIndex]!;
    const document = await createSourceDocument(unique.source);
    const scannedNodes: ScannedNode[] = [];
    const presentTypes = new Set<string>();
    walkDocumentNodes(document, (node) => {
      scannedNodes.push({ node, props: undefined });
      presentTypes.add(node.type);
    });

    const parentMatches = new Map<
      string,
      readonly {
        readonly entry: ScannedNode;
        readonly parentSteps: readonly ConcreteStep[];
        readonly candidateIndex: number;
      }[]
    >();
    const matchesForParent = (
      parentKey: string,
      parent: readonly PathSegment[],
    ): readonly {
      readonly entry: ScannedNode;
      readonly parentSteps: readonly ConcreteStep[];
      readonly candidateIndex: number;
    }[] => {
      const cached = parentMatches.get(parentKey);
      if (cached !== undefined) return cached;
      const matched: {
        readonly entry: ScannedNode;
        readonly parentSteps: readonly ConcreteStep[];
        readonly candidateIndex: number;
      }[] = [];
      let candidateIndex = 0;
      for (const entry of scannedNodes) {
        const parentSteps = resolveParentPath(
          getScannedNodeProps(entry),
          parent,
        );
        if (parentSteps !== undefined) {
          matched.push({ entry, parentSteps, candidateIndex });
          candidateIndex += 1;
        }
      }
      parentMatches.set(parentKey, matched);
      return matched;
    };

    for (const group of groups) {
      if (
        group.declaration !== undefined &&
        !presentTypes.has(group.declaration)
      ) {
        continue;
      }
      const matchingItems = group.items.filter(
        (item) =>
          item.exemption.capability === undefined ||
          unique.capabilities.has(item.exemption.capability),
      );
      if (matchingItems.length === 0) continue;

      const representatives: {
        readonly entry: ScannedNode;
        readonly parentSteps: readonly ConcreteStep[];
        readonly candidateIndex: number;
        readonly parentMode: ParentLayoutMode | undefined;
      }[] = [];
      const seenKeys = new Set<string>();
      for (const candidate of matchesForParent(group.parentKey, group.parent)) {
        const nodeType = candidate.entry.node.type;
        if (group.declaration !== undefined && nodeType !== group.declaration) {
          continue;
        }
        // A node with `motion: false` opts out of effect processing entirely; it neither accepts
        // nor rejects the value, so it is not a candidate site for motion-effect exemptions.
        if (
          group.isMotionRoot &&
          getScannedNodeProps(candidate.entry)["motion"] === false
        ) {
          continue;
        }
        const layoutParent = group.isStylePath
          ? findLayoutParent(candidate.entry.node)
          : undefined;
        const parentMode =
          layoutParent === undefined
            ? undefined
            : readContainerLayoutMode(layoutParent);
        if (layoutParent !== undefined) {
          group.layoutParentSourceIndices.add(sourceIndex);
        }
        // Keep one representative per `(declaration, parentLayoutMode)` so block, flex, and grid
        // parent containers are all verified independently rather than collapsing onto the first.
        const dedupeKey = `${nodeType}\u0000${parentMode ?? "none"}`;
        if (seenKeys.has(dedupeKey)) continue;
        seenKeys.add(dedupeKey);
        representatives.push({ ...candidate, parentMode });
      }
      if (representatives.length === 0) continue;

      for (const {
        entry,
        parentSteps,
        candidateIndex,
        parentMode,
      } of representatives) {
        const restoreOrder = prioritizeTargetSlide(document, entry.node);
        try {
          for (const item of matchingItems) {
            let restore: (() => void) | undefined;
            try {
              restore = injectValueWithRestore(
                entry.node,
                getScannedNodeProps(entry),
                parentSteps,
                item.leafKey,
                item.exemption.value,
              );
            } catch (error) {
              item.lastUnexpectedError = error;
              continue;
            }
            item.injectedCount += 1;
            if (parentMode !== undefined) {
              item.hasLayoutParent = true;
              item.testedParentModes.add(parentMode);
            }
            try {
              await harness.resolve(document);
              const modeSuffix =
                parentMode === undefined ? "" : ` [parent=${parentMode}]`;
              item.acceptedSites.push(
                `${unique.source.scenarioId} (${unique.source.author}) candidate#${candidateIndex}${modeSuffix}`,
              );
            } catch (error) {
              if (error instanceof BuildError) {
                item.rejectedByBuildErrorCount += 1;
              } else {
                item.lastUnexpectedError = error;
              }
            } finally {
              restore();
            }
          }
        } finally {
          restoreOrder();
        }
      }
    }
  }

  // Active 3-layout-mode pass: for style/positioning exemptions on child nodes whose naturally
  // authored documents did not cover all three parent container modes (`block`, `flex`, `grid`),
  // switch an enclosing container to each missing mode, confirm the unmutated baseline resolves
  // cleanly (preventing sibling false positives), and verify resolve rejects the injected value.
  const styleGroupsNeedingModes = groups.filter(
    (group) =>
      group.isStylePath &&
      group.items.some(
        (item) =>
          item.hasLayoutParent &&
          item.testedParentModes.size < requiredParentLayoutModes.length,
      ),
  );
  if (styleGroupsNeedingModes.length > 0) {
    const candidateSourceIndices = new Set<number>();
    for (const group of styleGroupsNeedingModes) {
      for (const idx of group.layoutParentSourceIndices) {
        candidateSourceIndices.add(idx);
      }
    }
    for (const sourceIndex of candidateSourceIndices) {
      const pendingGroups = styleGroupsNeedingModes.filter(
        (group) =>
          group.layoutParentSourceIndices.has(sourceIndex) &&
          group.items.some(
            (item) =>
              item.hasLayoutParent &&
              item.testedParentModes.size < requiredParentLayoutModes.length,
          ),
      );
      if (pendingGroups.length === 0) continue;
      const unique = uniqueSources[sourceIndex]!;
      const document = await createSourceDocument(unique.source);
      const scannedNodes: ScannedNode[] = [];
      walkDocumentNodes(document, (node) => {
        scannedNodes.push({ node, props: undefined });
      });
      const baselineValidity = new Map<string, boolean>();
      const containerIds = new WeakMap<CommonNode, number>();
      let nextContainerId = 1;
      const getContainerId = (container: CommonNode): number => {
        let id = containerIds.get(container);
        if (id === undefined) {
          id = nextContainerId++;
          containerIds.set(container, id);
        }
        return id;
      };

      for (const group of pendingGroups) {
        for (const mode of requiredParentLayoutModes) {
          const itemsNeedingMode = group.items.filter(
            (item) =>
              item.hasLayoutParent &&
              !item.testedParentModes.has(mode) &&
              (item.exemption.capability === undefined ||
                unique.capabilities.has(item.exemption.capability)),
          );
          if (itemsNeedingMode.length === 0) continue;

          // Prefer flow candidates (without `position: "absolute"`) so item positioning rules
          // are exercised under real parent flow semantics whenever possible.
          const candidateMatches: {
            readonly entry: ScannedNode;
            readonly parentSteps: readonly ConcreteStep[];
            readonly layoutParent: CommonNode;
            readonly isAbsolute: boolean;
          }[] = [];
          for (const entry of scannedNodes) {
            if (
              group.declaration !== undefined &&
              entry.node.type !== group.declaration
            ) {
              continue;
            }
            const layoutParent = findLayoutParent(entry.node);
            if (layoutParent === undefined) continue;
            const props = getScannedNodeProps(entry);
            const parentSteps = resolveParentPath(props, group.parent);
            if (parentSteps === undefined) continue;
            const style = props["style"];
            const isAbsolute =
              isRecordLike(style) && style["position"] === "absolute";
            candidateMatches.push({
              entry,
              parentSteps,
              layoutParent,
              isAbsolute,
            });
          }
          candidateMatches.sort(
            (left, right) => Number(left.isAbsolute) - Number(right.isAbsolute),
          );

          for (const candidate of candidateMatches) {
            const restoreOrder = prioritizeTargetSlide(
              document,
              candidate.entry.node,
            );
            const restoreMode = switchContainerLayoutMode(
              candidate.layoutParent,
              mode,
            );
            try {
              const baselineKey = `${getContainerId(candidate.layoutParent)}\u0000${mode}`;
              let baselineOk = baselineValidity.get(baselineKey);
              if (baselineOk === undefined) {
                try {
                  await harness.resolve(document);
                  baselineOk = true;
                } catch {
                  baselineOk = false;
                }
                baselineValidity.set(baselineKey, baselineOk);
              }
              if (!baselineOk) continue;

              const props = getScannedNodeProps(candidate.entry);
              for (const item of itemsNeedingMode) {
                let restore: (() => void) | undefined;
                try {
                  restore = injectValueWithRestore(
                    candidate.entry.node,
                    props,
                    candidate.parentSteps,
                    item.leafKey,
                    item.exemption.value,
                  );
                } catch (error) {
                  item.lastUnexpectedError = error;
                  continue;
                }
                item.injectedCount += 1;
                item.testedParentModes.add(mode);
                try {
                  await harness.resolve(document);
                  item.acceptedSites.push(
                    `${unique.source.scenarioId} (${unique.source.author}) [parent=${mode}]`,
                  );
                } catch (error) {
                  if (error instanceof BuildError) {
                    item.rejectedByBuildErrorCount += 1;
                  } else {
                    item.lastUnexpectedError = error;
                  }
                } finally {
                  restore();
                }
              }
              break;
            } finally {
              restoreMode();
              restoreOrder();
            }
          }
        }
      }
    }
  }

  for (const state of states) {
    if (state.leafKey === undefined) {
      failures.set(state.index, {
        exemption: state.exemption,
        message: `Unusable exemption ${JSON.stringify(state.exemption.path)} does not target a named property key, so no rejectable injection site can be proven.`,
      });
      continue;
    }
    if (state.injectedCount === 0) {
      failures.set(state.index, {
        exemption: state.exemption,
        message: `No registered document provides a candidate injection site for ${JSON.stringify(state.exemption.path)}.`,
      });
      continue;
    }
    if (state.acceptedSites.length > 0) {
      failures.set(state.index, {
        exemption: state.exemption,
        message: `The value was accepted during resolve at ${state.acceptedSites.slice(0, 3).join(", ")}; every candidate site must reject with BuildError.`,
      });
      continue;
    }
    if (state.rejectedByBuildErrorCount !== state.injectedCount) {
      failures.set(state.index, {
        exemption: state.exemption,
        message: `Expected every injected candidate (${state.injectedCount}) to fail with BuildError, but only ${state.rejectedByBuildErrorCount} threw BuildError${state.lastUnexpectedError === undefined ? "" : ` (last error: ${describeError(state.lastUnexpectedError)})`}.`,
      });
      continue;
    }
    if (state.isStylePath && state.hasLayoutParent) {
      const missingModes = requiredParentLayoutModes.filter(
        (mode) => !state.testedParentModes.has(mode),
      );
      if (missingModes.length > 0) {
        failures.set(state.index, {
          exemption: state.exemption,
          message: `Expected style/positioning exemption to be verified under all parent container layout modes (block, flex, grid), but missing candidate verification for: ${missingModes.join(", ")}.`,
        });
      }
    }
  }

  return failures;
}

function describeError(error: unknown): string {
  if (error instanceof Error) return `${error.name}: ${error.message}`;
  return typeof error === "string" ? error : "unknown error";
}

async function verifyDoesNotAffectOutput(
  exemption: Extract<AuthorValueExemption, { type: "does-not-affect-output" }>,
  path: readonly PathSegment[],
  sources: readonly UniqueVerificationSource[],
  harness: AuthorValueExemptionHarness,
): Promise<AuthorValueExemptionFailure | undefined> {
  let foundCandidate = false;
  let lastError: unknown;
  for (const { source, capabilities } of sources) {
    if (
      exemption.capability !== undefined &&
      !capabilities.has(exemption.capability)
    ) {
      continue;
    }
    const base = await createSourceDocument(source);
    const hasCandidate = findInjectionCandidates(base, path).some(
      (candidate) =>
        exemption.declaration === undefined ||
        candidate.node.type === exemption.declaration,
    );
    if (!hasCandidate) continue;
    const variant = await createSourceDocument(source);
    if (base === variant) {
      throw new Error(
        `Document factory for ${source.scenarioId} (${source.author}) returned the same mutable reference for base and variant; exemption ${JSON.stringify(exemption.path)} cannot be proven.`,
      );
    }
    const variantCandidate = findInjectionCandidates(variant, path).find(
      (candidate) =>
        exemption.declaration === undefined ||
        candidate.node.type === exemption.declaration,
    );
    if (variantCandidate === undefined) continue;
    foundCandidate = true;
    try {
      injectValue(variantCandidate, exemption.value);
      await harness.resolve(base);
      await harness.resolve(variant);
      const basePackage = await harness.emitPackage(base);
      const variantPackage = await harness.emitPackage(variant);
      const left = harness.readPackage(basePackage);
      const right = harness.readPackage(variantPackage);
      if (samePackage(left, right)) return undefined;
      return {
        exemption,
        message: `Changing only this value changed the written package (${packageDiff(left, right)}).`,
      };
    } catch (error) {
      lastError = error;
    }
  }
  if (!foundCandidate) {
    return {
      exemption,
      message: `No registered capability scenario authors the parent path of ${JSON.stringify(exemption.path)}.`,
    };
  }
  return {
    exemption,
    message: `The base or variant document could not be written${lastError === undefined ? "" : ` (last error: ${describeError(lastError)})`}.`,
  };
}

function isOpaqueHandleCompatible(
  handle: OpaqueHandleKind,
  value: unknown,
): boolean {
  switch (handle) {
    case "Uint8Array":
      return value instanceof Uint8Array;
    case "Date":
      return value instanceof Date;
    case "AbortSignal":
      return typeof value === "object" && value !== null && "aborted" in value;
    case "URL":
      return value instanceof URL;
    case "FontProvider":
      return typeof value === "function";
    case "CommonNode":
      return isCommonNodeLike(value);
    case "CommonContainer":
      return (
        typeof value === "object" &&
        value !== null &&
        "children" in value &&
        "append" in value
      );
    case "ReactElement":
      return typeof value === "object" && value !== null;
    case "Theme":
    case "MorphKey":
    case "MotionScopeHandle":
    case "SlideLayoutDefinition":
    case "SlideLayoutContainer":
      return (
        (typeof value === "object" && value !== null) ||
        typeof value === "function"
      );
  }
  return false;
}

async function verifyOpaque(
  exemption: Extract<AuthorValueExemption, { type: "opaque" }>,
  walked: WalkedRoots,
  observed: DocumentValues,
): Promise<AuthorValueExemptionFailure | undefined> {
  const pattern = parsePath(exemption.path);
  const targets = walked.opaque.filter(
    (target) =>
      exemptionMatchesScope(exemption, target) &&
      matchesPath(pattern, parsePath(target.path)),
  );
  if (targets.length === 0) {
    return {
      exemption,
      message: `${JSON.stringify(exemption.path)} is not a public opaque handle path.`,
    };
  }
  const byHandle = new Map<OpaqueHandleKind, OpaqueTarget[]>();
  for (const target of targets) {
    const bucket = byHandle.get(target.handle) ?? [];
    bucket.push(target);
    byHandle.set(target.handle, bucket);
  }
  for (const [handle, group] of byHandle) {
    const allowedDeclarations = new Set(
      group.map((target) => target.declaration),
    );
    const matched = observed.all.some(
      (actual) =>
        allowedDeclarations.has(actual.declaration) &&
        matchesPath(pattern, actual.segments) &&
        isOpaqueHandleCompatible(handle, actual.value),
    );
    if (!matched) {
      const sample = group[0]!;
      return {
        exemption,
        message: `No ${sample.capability} capability scenario supplies a legal ${handle} value for ${JSON.stringify(exemption.path)}.`,
      };
    }
  }
  return undefined;
}

/**
 * Verifies exemptions with the only accepted evidence: a typed resolve rejection, an identical
 * emitted package, or a legal sealed handle value in a scenario. Synthetic tests inject their own
 * harness; the capability check uses the real resolve and emit stages.
 */
export async function verifyAuthorValueExemptions(input: {
  readonly roots: readonly PublicTypeRoot[];
  readonly documents: readonly AuthorValueDocument[];
  readonly sources: readonly AuthorValueVerificationSource[];
  readonly exemptions: readonly AuthorValueExemption[];
  readonly harness: AuthorValueExemptionHarness;
}): Promise<readonly AuthorValueExemptionFailure[]> {
  const failuresByIndex = new Map<number, AuthorValueExemptionFailure>();
  const opaqueEntries: {
    readonly index: number;
    readonly exemption: Extract<AuthorValueExemption, { type: "opaque" }>;
  }[] = [];
  const unusableEntries: {
    readonly index: number;
    readonly exemption: Extract<AuthorValueExemption, { type: "unusable" }>;
    readonly path: readonly PathSegment[];
  }[] = [];
  const noOpEntries: {
    readonly index: number;
    readonly exemption: Extract<
      AuthorValueExemption,
      { type: "does-not-affect-output" }
    >;
    readonly path: readonly PathSegment[];
  }[] = [];

  for (const [index, exemption] of input.exemptions.entries()) {
    if (exemption.reason.trim() === "") continue;
    if (exemption.type === "opaque") {
      opaqueEntries.push({ index, exemption });
    } else if (exemption.type === "unusable") {
      unusableEntries.push({
        index,
        exemption,
        path: parsePath(exemption.path),
      });
    } else {
      noOpEntries.push({
        index,
        exemption,
        path: parsePath(exemption.path),
      });
    }
  }

  // Run opaque checks first so the full observed-target index can be reclaimed before unusable
  // resolution sweeps start.
  if (opaqueEntries.length > 0) {
    const walked = walkRoots(input.roots);
    const observed = collectDocumentValues(input.documents, {
      includeNonCanonical: true,
    });
    for (const { index, exemption } of opaqueEntries) {
      const failure = await verifyOpaque(exemption, walked, observed);
      if (failure !== undefined) failuresByIndex.set(index, failure);
    }
  }

  const uniqueSources = deduplicateVerificationSources(input.sources);
  if (unusableEntries.length > 0) {
    const unusableFailures = await verifyUnusableExemptions(
      unusableEntries,
      uniqueSources,
      input.harness,
    );
    for (const [index, failure] of unusableFailures) {
      failuresByIndex.set(index, failure);
    }
  }

  for (const { index, exemption, path } of noOpEntries) {
    const failure = await verifyDoesNotAffectOutput(
      exemption,
      path,
      uniqueSources,
      input.harness,
    );
    if (failure !== undefined) failuresByIndex.set(index, failure);
  }

  return [...failuresByIndex.entries()]
    .sort(([left], [right]) => left - right)
    .map(([, failure]) => failure);
}

/**
 * Builds both authoring entries for every registered scenario without resolving, emitting,
 * painting, or validating. Value coverage only needs declaration props, so this avoids rerunning
 * the acceptance pipeline.
 */
export async function collectAuthorValueDocuments(
  capabilities: readonly OfficialCapabilityName[],
  scenarios: AuthorValueScenarioRegistry,
): Promise<readonly AuthorValueDocument[]> {
  const documents: AuthorValueDocument[] = [];
  for (const capability of capabilities) {
    for (const scenario of scenarios[capability]) {
      assert.equal(
        scenario.capability,
        capability,
        `Scenario ${scenario.id} is registered under ${capability} but declares ${scenario.capability}`,
      );
      documents.push({
        capability,
        scenarioId: scenario.id,
        author: "jsx",
        document: await expandDocument(scenario.jsx()),
      });
      documents.push({
        capability,
        scenarioId: scenario.id,
        author: "document",
        document: scenario.document(),
      });
    }
  }
  return documents;
}

/** Lazy constructors used to inject one exempted value into a fresh scenario document. */
export function collectAuthorValueVerificationSources(
  capabilities: readonly OfficialCapabilityName[],
  scenarios: AuthorValueScenarioRegistry,
): readonly AuthorValueVerificationSource[] {
  const sources: AuthorValueVerificationSource[] = [];
  const seen = new Set<string>();
  for (const capability of capabilities) {
    for (const scenario of scenarios[capability]) {
      for (const author of ["jsx", "document"] as const) {
        const key = `${capability}\u0000${scenario.id}\u0000${author}`;
        if (seen.has(key)) continue;
        seen.add(key);
        sources.push({
          capability,
          scenarioId: scenario.id,
          author,
          create: () =>
            author === "jsx"
              ? expandDocument(scenario.jsx())
              : Promise.resolve(scenario.document()),
        });
      }
    }
  }
  return sources;
}
