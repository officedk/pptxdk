import assert from "node:assert/strict";

import { BuildError, type CommonNode } from "@officedk/pptxdk";
import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";

import type { CapabilityScenario } from "../acceptance/acceptance-runner.ts";
import { expandDocument } from "../acceptance/adapters.ts";
import type {
  OpaqueHandleKind,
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

export type AuthorValueCoverageReport = {
  /** Public type values that no registered scenario exercises and no exemption covers. */
  readonly missing: readonly AuthorValuePair[];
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
  readonly capability: OfficialCapabilityName;
  /** Public declaration that mounts this root. */
  readonly declaration: string;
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

/** Parses paths such as `theme`, `style.background`, `groups[]`, or `axes.*.min`. */
function parsePath(path: string): readonly PathSegment[] {
  if (path === "") return [];
  const segments: PathSegment[] = [];
  for (const part of path.split(".")) {
    if (part === "") continue;
    if (part === "*") {
      segments.push({ kind: "anyKey" });
    } else if (part === "**") {
      segments.push({ kind: "rest" });
    } else if (part.endsWith("[]")) {
      const key = part.slice(0, -2);
      segments.push(key === "*" ? { kind: "anyKey" } : { kind: "key", key }, {
        kind: "item",
      });
    } else {
      segments.push({ kind: "key", key: part });
    }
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
          `${state.capability}\u0000${state.declaration}\u0000${state.root}\u0000u:${node.typeId}`,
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
        `${state.capability}\u0000${state.declaration}\u0000${state.root}\u0000l:${node.typeId}:${formatPath(path)}`,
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
          declaration: root.declaration,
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
      const merged = {
        key,
        capability: existing.capability,
        declaration: existing.declaration,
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
 * top-level property root. `ThemeColor` inside a `SlideBackground` wrapper, for
 * example, does not need a second independent pass over the same scheme colors.
 *
 * Domains never merge across top-level roots (`enter`, `emphasis`, `exit`,
 * `motion`, `notesHeaderFooter`, `placeholders`, ...). Each unexempted root must
 * be covered on its own, so one covered mount point can never mask a sibling.
 */
function subsumeDomains(
  domains: readonly ValueDomain[],
): readonly ValueDomain[] {
  const byRoot = new Map<string, ValueDomain[]>();
  for (const domain of domains) {
    const key = `${domain.capability}\u0000${domain.declaration}\u0000${domain.root}`;
    const bucket = byRoot.get(key) ?? [];
    byRoot.set(key, [...bucket, domain]);
  }
  const result: ValueDomain[] = [];
  for (const bucket of byRoot.values()) {
    const ordered = [...bucket].sort(
      (left, right) =>
        right.values.size - left.values.size ||
        left.key.localeCompare(right.key),
    );
    const kept: ValueDomain[] = [];
    for (const domain of ordered) {
      const target = kept.find((candidate) =>
        [...domain.values].every((value) => candidate.values.has(value)),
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
      kept[kept.indexOf(target)] = {
        ...target,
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
    for (const [value, paths] of domain.pathsByValue) {
      for (const path of paths) {
        const pair = {
          capability: domain.capability,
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
 * Observations stay attributed to both the capability whose scenario authored them and the exact
 * public declaration (`node.type`) that mounted the prop. A document registered under `box` cannot
 * satisfy a `shape` domain, and within one capability a `slide-layout` node cannot satisfy a
 * `slide-master` or `slide` domain at a shared top-level root.
 */
function collectDocumentValues(
  documents: readonly AuthorValueDocument[],
  options: { readonly includeNonCanonical?: boolean } = {},
): ReadonlyMap<OfficialCapabilityName, DocumentValues> {
  const includeNonCanonical = options.includeNonCanonical ?? true;
  const accessorCache: AccessorCache = new WeakMap();
  const valuesByCapability = new Map<OfficialCapabilityName, ActualTarget[]>();
  for (const document of documents) {
    const values = valuesByCapability.get(document.capability) ?? [];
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
    valuesByCapability.set(document.capability, values);
  }
  const byCapability = new Map<OfficialCapabilityName, DocumentValues>();
  for (const [capability, values] of valuesByCapability) {
    const byValue = new Map<string, ActualTarget[]>();
    for (const value of values) {
      if (value.canonical === undefined) continue;
      const bucket = byValue.get(value.canonical);
      if (bucket === undefined) byValue.set(value.canonical, [value]);
      else bucket.push(value);
    }
    byCapability.set(capability, {
      canonicalByValue: byValue,
      all: values,
    });
  }
  return byCapability;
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
 * Compares public type values against the documents of registered capability
 * scenarios. Exemptions remove one specific value at one specific path; a
 * shared type never loses its coverage requirement at other mounted paths.
 */
export function analyzeAuthorValueCoverage(
  input: AuthorValueCoverageInput,
): AuthorValueCoverageReport {
  const walked = walkRoots(input.roots);
  const actual = collectDocumentValues(input.documents, {
    includeNonCanonical: false,
  });
  const opaquePaths = new Set(walked.opaque.map((target) => target.path));
  const exemptedValues = new Map<string, Set<string>>();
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
          domain.capability !== exemption.capability) ||
        (exemption.declaration !== undefined &&
          domain.declaration !== exemption.declaration)
      ) {
        continue;
      }
      if (!valuePaths(domain, value).includes(exemption.path)) continue;
      matched = true;
      const key = `${domain.key}\u0000${value}`;
      const paths = exemptedValues.get(key) ?? new Set<string>();
      paths.add(exemption.path);
      exemptedValues.set(key, paths);
    }
    if (!matched) staleExemptions.push(exemption);
  }

  const missing: AuthorValuePair[] = [];
  for (const domain of walked.domains) {
    for (const value of [...domain.values].sort()) {
      const remaining = valuePaths(domain, value).filter(
        (path) => !exemptedValues.get(`${domain.key}\u0000${value}`)?.has(path),
      );
      if (remaining.length === 0) continue;
      const candidates =
        actual.get(domain.capability)?.canonicalByValue.get(value) ?? [];
      const covered = remaining.some((path) => {
        const segments = domain.segmentsByPath.get(path) ?? parsePath(path);
        return candidates.some(
          (candidate) =>
            candidate.declaration === domain.declaration &&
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
        domain.capability === scope.capability) &&
      (scope.declaration === undefined ||
        domain.declaration === scope.declaration) &&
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
      `- missing value: capability ${JSON.stringify(entry.capability)} path ${JSON.stringify(entry.path)} value ${entry.value} is never authored by a registered capability scenario`,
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

type InjectionCandidate = {
  readonly node: CommonNode;
  readonly parent: readonly PathSegment[];
  readonly key: string;
};

function isRecordLike(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function locateParent(
  value: unknown,
  segments: readonly PathSegment[],
): unknown {
  let current = value;
  for (const segment of segments) {
    if (segment.kind === "key") {
      if (!isRecordLike(current) || !(segment.key in current)) return undefined;
      current = current[segment.key];
    } else if (segment.kind === "item") {
      if (!Array.isArray(current) || current.length === 0) return undefined;
      current = current[0];
    } else {
      if (!isRecordLike(current)) return undefined;
      const key = Object.keys(current)[0];
      if (key === undefined) return undefined;
      current = current[key];
    }
  }
  return current;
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
    if (locateParent(node.props, parent) !== undefined) {
      candidates.push({ node, parent, key: key.key });
    }
  });
  return candidates;
}

function injectAtPath(
  value: unknown,
  segments: readonly PathSegment[],
  key: string,
  injected: unknown,
): unknown {
  if (segments.length === 0) {
    if (!isRecordLike(value)) return { [key]: injected };
    return { ...value, [key]: injected };
  }
  const [segment, ...rest] = segments;
  if (segment === undefined) return value;
  if (segment.kind === "key") {
    if (!isRecordLike(value)) {
      throw new Error(`Cannot traverse ${JSON.stringify(segment.key)}.`);
    }
    return {
      ...value,
      [segment.key]: injectAtPath(value[segment.key], rest, key, injected),
    };
  }
  if (segment.kind === "item") {
    if (!Array.isArray(value) || value.length === 0) {
      throw new Error("Cannot traverse an empty array.");
    }
    const copy = [...value];
    copy[0] = injectAtPath(copy[0], rest, key, injected);
    return copy;
  }
  if (!isRecordLike(value)) throw new Error("Cannot traverse a record.");
  const recordKey = Object.keys(value)[0];
  if (recordKey === undefined)
    throw new Error("Cannot traverse an empty record.");
  return {
    ...value,
    [recordKey]: injectAtPath(value[recordKey], rest, key, injected),
  };
}

function injectValue(candidate: InjectionCandidate, value: unknown): void {
  const first = candidate.parent[0];
  if (first === undefined) {
    candidate.node.set({ [candidate.key]: value });
    return;
  }
  if (first.kind !== "key") {
    throw new Error("Cannot inject a value without a root property.");
  }
  const nextValue = injectAtPath(
    candidate.node.props[first.key],
    candidate.parent.slice(1),
    candidate.key,
    value,
  );
  if (first.key === "style") {
    candidate.node.style(nextValue as never);
    return;
  }
  if (first.key === "children") {
    throw new Error("Cannot inject a child node value.");
  }
  candidate.node.set({ [first.key]: nextValue });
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
  parent: readonly PathSegment[],
  key: string,
  value: unknown,
): () => void {
  const first = parent[0];
  if (first === undefined) {
    const previous = originalProps[key];
    node.set({ [key]: value });
    return () => {
      node.set({ [key]: previous });
    };
  }
  if (first.kind !== "key") {
    throw new Error("Cannot inject a value without a root property.");
  }
  if (first.key === "children") {
    throw new Error("Cannot inject a child node value.");
  }
  if (first.key === "style") {
    const originalStyle = originalProps["style"];
    const styleRecord = isRecordLike(originalStyle) ? originalStyle : {};
    const rest = parent.slice(1);
    if (rest.length === 0) {
      const previous = styleRecord[key];
      node.style({ [key]: value });
      return () => {
        node.style({ [key]: previous });
      };
    }
    const styleSegment = rest[0];
    if (styleSegment?.kind === "key") {
      const previous = styleRecord[styleSegment.key];
      const nextNested = injectAtPath(previous, rest.slice(1), key, value);
      node.style({ [styleSegment.key]: nextNested });
      return () => {
        node.style({ [styleSegment.key]: previous });
      };
    }
    const nextStyle = injectAtPath(originalStyle, rest, key, value);
    node.style(nextStyle as never);
    return () => {
      node.style(styleRecord);
    };
  }
  const previous = originalProps[first.key];
  const nextValue = injectAtPath(previous, parent.slice(1), key, value);
  node.set({ [first.key]: nextValue });
  return () => {
    node.set({ [first.key]: previous });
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
  readonly leafKey: string;
  injectedCount: number;
  rejectedByBuildErrorCount: number;
  readonly acceptedSites: string[];
  lastUnexpectedError: unknown;
};

type UnusableCandidateGroup = {
  readonly parentKey: string;
  readonly parent: readonly PathSegment[];
  readonly declaration: string | undefined;
  readonly isMotionRoot: boolean;
  readonly items: UnusableExemptionState[];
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
    if (leaf?.kind !== "key") continue;
    const parent = entry.path.slice(0, -1);
    const parentKey = formatPath(parent);
    const isMotionRoot = isMotionEffectPath(entry.path);
    const state: UnusableExemptionState = {
      index: entry.index,
      exemption: entry.exemption,
      parent,
      leafKey: leaf.key,
      injectedCount: 0,
      rejectedByBuildErrorCount: 0,
      acceptedSites: [],
      lastUnexpectedError: undefined,
    };
    states.push(state);
    const groupKey = `${parentKey}\u0000${entry.exemption.declaration ?? "*"}\u0000${isMotionRoot ? "1" : "0"}`;
    let group = groupsByKey.get(groupKey);
    if (group === undefined) {
      group = {
        parentKey,
        parent,
        declaration: entry.exemption.declaration,
        isMotionRoot,
        items: [],
      };
      groupsByKey.set(groupKey, group);
    }
    group.items.push(state);
  }
  const groups = [...groupsByKey.values()];

  for (const unique of uniqueSources) {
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
        readonly candidateIndex: number;
      }[]
    >();
    const matchesForParent = (
      parentKey: string,
      parent: readonly PathSegment[],
    ): readonly {
      readonly entry: ScannedNode;
      readonly candidateIndex: number;
    }[] => {
      const cached = parentMatches.get(parentKey);
      if (cached !== undefined) return cached;
      const matched: {
        readonly entry: ScannedNode;
        readonly candidateIndex: number;
      }[] = [];
      let candidateIndex = 0;
      for (const entry of scannedNodes) {
        if (locateParent(getScannedNodeProps(entry), parent) !== undefined) {
          matched.push({ entry, candidateIndex });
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
        readonly candidateIndex: number;
      }[] = [];
      const candidateTypes = new Set<string>();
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
        // Style/parameter validation is uniform per declaration kind. One representative per kind
        // proves every candidate kind rejects without re-resolving hundreds of identical nodes.
        if (candidateTypes.has(nodeType)) continue;
        candidateTypes.add(nodeType);
        representatives.push(candidate);
      }
      if (representatives.length === 0) continue;

      for (const { entry, candidateIndex } of representatives) {
        const restoreOrder = prioritizeTargetSlide(document, entry.node);
        try {
          for (const item of matchingItems) {
            let restore: (() => void) | undefined;
            try {
              restore = injectValueWithRestore(
                entry.node,
                getScannedNodeProps(entry),
                group.parent,
                item.leafKey,
                item.exemption.value,
              );
            } catch (error) {
              item.lastUnexpectedError = error;
              continue;
            }
            item.injectedCount += 1;
            try {
              await harness.resolve(document);
              item.acceptedSites.push(
                `${unique.source.scenarioId} (${unique.source.author}) candidate#${candidateIndex}`,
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

  for (const state of states) {
    if (state.injectedCount === 0) {
      // The path is not mounted by any registered scenario, so no candidate can accept the value.
      // Treat the universal claim as vacuously true; if a future scenario mounts the slot, this
      // exemption is re-tested against it and fails loudly when resolve accepts the value.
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
  observed: ReadonlyMap<OfficialCapabilityName, DocumentValues>,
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
  for (const target of targets) {
    const matched = (observed.get(target.capability)?.all ?? []).some(
      (actual) =>
        actual.declaration === target.declaration &&
        matchesPath(pattern, actual.segments) &&
        isOpaqueHandleCompatible(target.handle, actual.value),
    );
    if (!matched) {
      return {
        exemption,
        message: `No ${target.capability} capability scenario supplies a legal ${target.handle} value for ${JSON.stringify(exemption.path)}.`,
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
