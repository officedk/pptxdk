import assert from "node:assert/strict";

import { BuildError, type CommonNode } from "@officedk/pptxdk";
import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";
import type { AuthorSchemaRoot } from "@pptxdk/core/author-schema-roots";
import type { z } from "zod";

import type { CapabilityScenario } from "../acceptance/acceptance-runner.ts";
import { expandDocument } from "../acceptance/adapters.ts";

export type AuthorValueScenarioRegistry = Readonly<
  Record<OfficialCapabilityName, readonly CapabilityScenario[]>
>;

/**
 * One author schema value that a capability scenario must exercise.
 * `value` is the JSON rendering used in failure messages.
 */
export type AuthorValuePair = {
  readonly capability: OfficialCapabilityName;
  readonly path: string;
  readonly value: string;
};

/** A `z.custom` path whose interior cannot be enumerated by the generic schema walker. */
export type AuthorSchemaOpaquePath = {
  readonly capability: OfficialCapabilityName;
  readonly path: string;
};

export type AuthorSchemaUnsupportedPath = {
  readonly capability: OfficialCapabilityName;
  readonly path: string;
  readonly nodeType: string;
};

/**
 * An exemption whose validity is machine-checked. `unusable` and `does-not-affect-output`
 * target one enumerated value; `opaque` targets a `z.custom` path and must be proven by a legal
 * value in a registered capability scenario.
 */
export type AuthorValueExemption =
  | {
      readonly type: "does-not-affect-output";
      readonly path: string;
      readonly value: unknown;
      readonly reason: string;
    }
  | {
      readonly type: "unusable";
      readonly path: string;
      readonly value: unknown;
      readonly reason: string;
    }
  | {
      readonly type: "opaque";
      readonly path: string;
      readonly reason: string;
    };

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
  /** Schema values that no registered scenario exercises and no value exemption covers. */
  readonly missing: readonly AuthorValuePair[];
  /** Opaque `z.custom` paths without an opaque exemption. */
  readonly unregisteredOpaque: readonly AuthorSchemaOpaquePath[];
  /** Exemption paths or path/value pairs that no longer exist in the author schemas. */
  readonly staleExemptions: readonly AuthorValueExemption[];
  /** Exemption entries without a non-empty reason. */
  readonly unexplainedExemptions: readonly AuthorValueExemption[];
  /** Exemptions attached to the wrong kind of schema path. */
  readonly invalidExemptions: readonly AuthorValueInvalidExemption[];
  /** Schema constructs the walker cannot enumerate; these are checker gaps, not author values. */
  readonly unsupported: readonly AuthorSchemaUnsupportedPath[];
};

export type AuthorValueCoverageInput = {
  readonly roots: readonly AuthorSchemaRoot[];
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
  | { readonly kind: "anyKey" };

type SchemaValueTarget = AuthorValuePair & {
  readonly segments: readonly PathSegment[];
};

type SchemaOpaqueTarget = AuthorSchemaOpaquePath & {
  readonly segments: readonly PathSegment[];
  readonly schema: z.ZodType;
};

type WalkedSchema = {
  readonly values: readonly SchemaValueTarget[];
  readonly opaque: readonly SchemaOpaqueTarget[];
  readonly unsupported: readonly AuthorSchemaUnsupportedPath[];
};

function formatPath(segments: readonly PathSegment[]): string {
  let formatted = "";
  for (const segment of segments) {
    if (segment.kind === "item") {
      formatted += "[]";
    } else if (segment.kind === "anyKey") {
      formatted += formatted === "" ? "*" : ".*";
    } else if (/^[A-Za-z_$][\w$]*$/u.test(segment.key)) {
      formatted += formatted === "" ? segment.key : `.${segment.key}`;
    } else {
      formatted += `[${JSON.stringify(segment.key)}]`;
    }
  }
  return formatted;
}

/** Parses registry paths such as `theme`, `style.background`, or `groups[]`. */
function parseRootPath(path: string): readonly PathSegment[] {
  if (path === "") return [];
  const segments: PathSegment[] = [];
  for (const part of path.split(".")) {
    if (part === "") continue;
    if (part.endsWith("[]")) {
      segments.push({ kind: "key", key: part.slice(0, -2) }, { kind: "item" });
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

type SchemaWalkState = {
  readonly capability: OfficialCapabilityName;
  readonly values: SchemaValueTarget[];
  readonly opaque: SchemaOpaqueTarget[];
  readonly unsupported: AuthorSchemaUnsupportedPath[];
};

const maximumSchemaDepth = 256;

function addSchemaValue(
  state: SchemaWalkState,
  path: readonly PathSegment[],
  rawValue: unknown,
): void {
  const value = canonicalValue(rawValue);
  if (value === undefined) return;
  state.values.push({
    capability: state.capability,
    path: formatPath(path),
    segments: path,
    value,
  });
}

function addOpaque(
  state: SchemaWalkState,
  path: readonly PathSegment[],
  schema: z.ZodType,
): void {
  state.opaque.push({
    capability: state.capability,
    path: formatPath(path),
    segments: path,
    schema,
  });
}

function addUnsupported(
  state: SchemaWalkState,
  path: readonly PathSegment[],
  nodeType: string,
): void {
  state.unsupported.push({
    capability: state.capability,
    path: formatPath(path),
    nodeType,
  });
}

type ZodDef = {
  readonly type: string;
  readonly innerType?: z.ZodType;
  readonly element?: z.ZodType;
  readonly items?: readonly z.ZodType[];
  readonly rest?: z.ZodType | null | undefined;
  readonly valueType?: z.ZodType;
  readonly keyType?: z.ZodType;
  readonly options?: readonly z.ZodType[];
  readonly entries?: Readonly<Record<string, unknown>>;
  readonly values?: readonly unknown[];
  readonly value?: unknown;
  readonly shape?: Readonly<Record<string, z.ZodType>>;
  readonly catchall?: z.ZodType | undefined;
  readonly left?: z.ZodType;
  readonly right?: z.ZodType;
  readonly in?: z.ZodType;
  readonly getter?: () => z.ZodType;
};

function zodDefOf(schema: z.ZodType | null | undefined): ZodDef | undefined {
  if (schema === null || schema === undefined || typeof schema !== "object") {
    return undefined;
  }
  return (schema as unknown as { readonly _zod?: { readonly def?: ZodDef } })
    ._zod?.def;
}

function walkSchema(
  schema: z.ZodType,
  path: readonly PathSegment[],
  state: SchemaWalkState,
  visited: Set<z.ZodType>,
  lazyStack: ReadonlySet<z.ZodType> = new Set(),
  depth = 0,
): void {
  if (depth > maximumSchemaDepth) {
    addUnsupported(state, path, "maximum-depth");
    return;
  }
  if (visited.has(schema)) return;
  // Shared style, color, and motion schemas are embedded at many author paths. Enumerating each
  // schema object once per capability keeps one representative path per value vocabulary, so a
  // scene does not have to repeat the same palette at every embedding site.
  visited.add(schema);
  const def = zodDefOf(schema);
  if (def === undefined || typeof def.type !== "string") {
    addUnsupported(state, path, "unknown");
    return;
  }
  switch (def.type) {
    case "enum": {
      const values =
        def.entries === undefined ? [] : Object.values(def.entries);
      for (const value of values) addSchemaValue(state, path, value);
      return;
    }
    case "literal": {
      for (const value of def.values ?? [def.value]) {
        addSchemaValue(state, path, value);
      }
      return;
    }
    case "union": {
      for (const option of def.options ?? []) {
        walkSchema(option, path, state, visited, lazyStack, depth + 1);
      }
      return;
    }
    case "object": {
      for (const [key, child] of Object.entries(def.shape ?? {})) {
        walkSchema(
          child,
          appendKey(path, key),
          state,
          visited,
          lazyStack,
          depth + 1,
        );
      }
      if (def.catchall !== undefined) {
        const catchallType = zodDefOf(def.catchall)?.type;
        if (catchallType !== undefined && catchallType !== "never") {
          walkSchema(
            def.catchall,
            appendAnyKey(path),
            state,
            visited,
            lazyStack,
            depth + 1,
          );
        }
      }
      return;
    }
    case "array": {
      if (def.element !== undefined) {
        walkSchema(
          def.element,
          appendItem(path),
          state,
          visited,
          lazyStack,
          depth + 1,
        );
      }
      return;
    }
    case "tuple": {
      for (const item of def.items ?? []) {
        walkSchema(
          item,
          appendItem(path),
          state,
          visited,
          lazyStack,
          depth + 1,
        );
      }
      if (def.rest !== undefined && def.rest !== null) {
        walkSchema(
          def.rest,
          appendItem(path),
          state,
          visited,
          lazyStack,
          depth + 1,
        );
      }
      return;
    }
    case "record": {
      if (def.valueType !== undefined) {
        walkSchema(
          def.valueType,
          appendAnyKey(path),
          state,
          visited,
          lazyStack,
          depth + 1,
        );
      }
      return;
    }
    case "intersection": {
      if (def.left !== undefined) {
        walkSchema(def.left, path, state, visited, lazyStack, depth + 1);
      }
      if (def.right !== undefined) {
        walkSchema(def.right, path, state, visited, lazyStack, depth + 1);
      }
      return;
    }
    case "pipe": {
      if (def.in !== undefined) {
        walkSchema(def.in, path, state, visited, lazyStack, depth + 1);
      }
      return;
    }
    case "custom": {
      addOpaque(state, path, schema);
      return;
    }
    case "lazy": {
      if (lazyStack.has(schema)) {
        addUnsupported(state, path, "recursive-lazy");
        return;
      }
      const nextStack = new Set(lazyStack);
      nextStack.add(schema);
      const target = def.getter?.();
      if (target === undefined) {
        addUnsupported(state, path, "lazy");
        return;
      }
      walkSchema(target, path, state, visited, nextStack, depth + 1);
      return;
    }
    case "optional":
    case "nullable":
    case "nonoptional":
    case "readonly":
    case "default":
    case "prefault":
    case "catch":
    case "success": {
      if (def.innerType !== undefined) {
        walkSchema(def.innerType, path, state, visited, lazyStack, depth + 1);
      } else {
        addUnsupported(state, path, def.type);
      }
      return;
    }
    case "any":
    case "unknown":
    case "never":
    case "void":
    case "undefined":
    case "null":
    case "boolean":
    case "string":
    case "number":
    case "bigint":
    case "nan":
    case "symbol":
    case "function":
    case "date":
    case "file":
      return;
    default:
      addUnsupported(state, path, def.type);
  }
}

/** Enumerates every enum, literal, and discriminated union value reachable from `roots`. */
export function enumerateAuthorSchemaValues(
  roots: readonly AuthorSchemaRoot[],
): readonly AuthorValuePair[] {
  return walkAuthorSchema(roots)
    .values.map(({ capability, path, value }) => ({
      capability,
      path,
      value,
    }))
    .sort(comparePairs);
}

function walkAuthorSchema(roots: readonly AuthorSchemaRoot[]): WalkedSchema {
  const values = new Map<string, SchemaValueTarget>();
  const opaque = new Map<string, SchemaOpaqueTarget>();
  const unsupported = new Map<string, AuthorSchemaUnsupportedPath>();
  const visitedByCapability = new Map<OfficialCapabilityName, Set<z.ZodType>>();
  for (const root of roots) {
    let visited = visitedByCapability.get(root.capability);
    if (visited === undefined) {
      visited = new Set();
      visitedByCapability.set(root.capability, visited);
    }
    const state: SchemaWalkState = {
      capability: root.capability,
      values: [],
      opaque: [],
      unsupported: [],
    };
    walkSchema(root.schema, parseRootPath(root.path), state, visited);
    for (const pair of state.values) {
      const key = `${pair.capability}\u0000${pair.path}\u0000${pair.value}`;
      if (!values.has(key)) values.set(key, pair);
    }
    for (const entry of state.opaque) {
      opaque.set(`${entry.capability}\u0000${entry.path}`, entry);
    }
    for (const entry of state.unsupported) {
      unsupported.set(
        `${entry.capability}\u0000${entry.path}\u0000${entry.nodeType}`,
        entry,
      );
    }
  }
  return {
    values: [...values.values()],
    opaque: [...opaque.values()],
    unsupported: [...unsupported.values()],
  };
}

function comparePairs(left: AuthorValuePair, right: AuthorValuePair): number {
  return (
    left.capability.localeCompare(right.capability) ||
    left.path.localeCompare(right.path) ||
    left.value.localeCompare(right.value)
  );
}

function isTraversable(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

type ActualTarget = {
  readonly segments: readonly PathSegment[];
  readonly value: unknown;
  readonly canonical: string | undefined;
};

function collectActualTargets(
  value: unknown,
  path: readonly PathSegment[],
  values: ActualTarget[],
  stack: Set<unknown>,
): void {
  const canonical = canonicalValue(value);
  values.push({ segments: path, value, canonical });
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
      for (const item of value)
        collectActualTargets(item, appendItem(path), values, stack);
    } finally {
      stack.delete(value);
    }
    return;
  }
  if (!isTraversable(value)) return;
  if (stack.has(value)) return;
  stack.add(value);
  try {
    for (const [key, item] of Object.entries(value)) {
      collectActualTargets(item, appendKey(path, key), values, stack);
    }
  } finally {
    stack.delete(value);
  }
}

type DocumentValues = {
  readonly canonicalByValue: ReadonlyMap<string, readonly ActualTarget[]>;
  readonly all: readonly ActualTarget[];
};

function collectDocumentValues(
  documents: readonly AuthorValueDocument[],
): DocumentValues {
  const values: ActualTarget[] = [];
  for (const document of documents) {
    const visit = (node: CommonNode): void => {
      collectActualTargets(node.props, [], values, new Set());
      for (const child of node.children) {
        if (
          typeof child === "object" &&
          child !== null &&
          "props" in child &&
          "children" in child
        ) {
          visit(child as CommonNode);
        }
      }
    };
    visit(document.document);
  }
  const byValue = new Map<string, ActualTarget[]>();
  for (const value of values) {
    if (value.canonical === undefined) continue;
    const bucket = byValue.get(value.canonical);
    if (bucket === undefined) byValue.set(value.canonical, [value]);
    else bucket.push(value);
  }
  return { canonicalByValue: byValue, all: values };
}

function matchesPath(
  pattern: readonly PathSegment[],
  actual: readonly PathSegment[],
): boolean {
  if (pattern.length !== actual.length) return false;
  for (let index = 0; index < pattern.length; index += 1) {
    const expected = pattern[index]!;
    const found = actual[index]!;
    if (expected.kind === "item") {
      if (found.kind !== "item") return false;
    } else if (expected.kind === "anyKey") {
      if (found.kind !== "key") return false;
    } else if (found.kind !== "key" || found.key !== expected.key) {
      return false;
    }
  }
  return true;
}

function describeExemption(exemption: AuthorValueExemption): string {
  return exemption.type === "opaque"
    ? `opaque exemption ${JSON.stringify(exemption.path)}`
    : `${exemption.type} exemption ${JSON.stringify(exemption.path)} = ${formatExemptionValue(exemption.value)}`;
}

/**
 * Compares author schema values against the documents of registered capability scenarios.
 * Value exemptions are path-and-value scoped; opaque exemptions are path scoped because one
 * custom schema instance can be embedded at several author paths.
 */
export function analyzeAuthorValueCoverage(
  input: AuthorValueCoverageInput,
): AuthorValueCoverageReport {
  const walked = walkAuthorSchema(input.roots);
  const actual = collectDocumentValues(input.documents);
  const valueKeys = new Set(
    walked.values.map((target) => `${target.path}\u0000${target.value}`),
  );
  const opaquePaths = new Set(walked.opaque.map((target) => target.path));
  const exemptedValues = new Set<string>();
  const exemptedOpaque = new Set<string>();
  const staleExemptions: AuthorValueExemption[] = [];
  const unexplainedExemptions: AuthorValueExemption[] = [];
  const invalidExemptions: AuthorValueInvalidExemption[] = [];

  for (const exemption of input.exemptions) {
    if (exemption.reason.trim() === "") unexplainedExemptions.push(exemption);
    if (exemption.type === "opaque") {
      if (opaquePaths.has(exemption.path)) {
        exemptedOpaque.add(exemption.path);
      } else if (valueKeysHasPath(walked.values, exemption.path)) {
        invalidExemptions.push({
          exemption,
          message:
            "An opaque exemption must target a z.custom path, not an enumerated value path.",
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
          "An enumerated value exemption cannot target a z.custom path; use an opaque exemption.",
      });
      continue;
    }
    const key = `${exemption.path}\u0000${value}`;
    if (valueKeys.has(key)) {
      exemptedValues.add(key);
    } else {
      staleExemptions.push(exemption);
    }
  }

  const missing: AuthorValuePair[] = [];
  for (const target of walked.values) {
    if (exemptedValues.has(`${target.path}\u0000${target.value}`)) continue;
    const candidates = actual.canonicalByValue.get(target.value) ?? [];
    if (
      !candidates.some((candidate) =>
        matchesPath(target.segments, candidate.segments),
      )
    ) {
      missing.push({
        capability: target.capability,
        path: target.path,
        value: target.value,
      });
    }
  }

  const unregisteredOpaque: AuthorSchemaOpaquePath[] = walked.opaque
    .filter((entry) => !exemptedOpaque.has(entry.path))
    .map(({ capability, path }) => ({ capability, path }))
    .sort(
      (left, right) =>
        left.capability.localeCompare(right.capability) ||
        left.path.localeCompare(right.path),
    );

  return {
    missing: missing.sort(comparePairs),
    unregisteredOpaque,
    staleExemptions: dedupeExemptions(staleExemptions).sort(compareExemptions),
    unexplainedExemptions: dedupeExemptions(unexplainedExemptions).sort(
      compareExemptions,
    ),
    invalidExemptions: dedupeInvalid(invalidExemptions),
    unsupported: [...walked.unsupported].sort(
      (left, right) =>
        left.capability.localeCompare(right.capability) ||
        left.path.localeCompare(right.path) ||
        left.nodeType.localeCompare(right.nodeType),
    ),
  };
}

function valueKeysHasPath(
  values: readonly SchemaValueTarget[],
  path: string,
): boolean {
  return values.some((target) => target.path === path);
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
    report.invalidExemptions.length > 0 ||
    report.unsupported.length > 0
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
      `- opaque schema path: capability ${JSON.stringify(entry.capability)} path ${JSON.stringify(entry.path)} is unenumerable and needs an opaque exemption`,
    );
  }
  for (const entry of report.staleExemptions) {
    lines.push(
      `- stale exemption: ${describeExemption(entry)} no longer exists in any author schema`,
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
  for (const entry of report.unsupported) {
    lines.push(
      `- unsupported schema: capability ${JSON.stringify(entry.capability)} path ${JSON.stringify(entry.path)} uses unhandled Zod node ${JSON.stringify(entry.nodeType)}`,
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
  const visit = (node: CommonNode): void => {
    if (locateParent(node.props, parent) !== undefined) {
      candidates.push({ node, parent, key: key.key });
    }
    for (const child of node.children) {
      if (
        typeof child === "object" &&
        child !== null &&
        "props" in child &&
        "children" in child
      ) {
        visit(child as CommonNode);
      }
    }
  };
  visit(document);
  return candidates;
}

function cloneAlongPath(
  value: unknown,
  segments: readonly PathSegment[],
): unknown {
  if (segments.length === 0) {
    if (Array.isArray(value)) return [...value];
    if (isRecordLike(value)) return { ...value };
    return value;
  }
  const [segment, ...rest] = segments;
  if (segment === undefined) return value;
  if (segment.kind === "key") {
    if (!isRecordLike(value)) {
      throw new Error(`Cannot traverse ${JSON.stringify(segment.key)}.`);
    }
    return {
      ...value,
      [segment.key]: cloneAlongPath(value[segment.key], rest),
    };
  }
  if (segment.kind === "item") {
    if (!Array.isArray(value) || value.length === 0) {
      throw new Error("Cannot traverse an empty array.");
    }
    const copy = [...value];
    copy[0] = cloneAlongPath(copy[0], rest);
    return copy;
  }
  if (!isRecordLike(value)) throw new Error("Cannot traverse a record.");
  const key = Object.keys(value)[0];
  if (key === undefined) throw new Error("Cannot traverse an empty record.");
  return { ...value, [key]: cloneAlongPath(value[key], rest) };
}

function injectValue(candidate: InjectionCandidate, value: unknown): void {
  if (
    candidate.parent.length === 1 &&
    candidate.parent[0]?.kind === "key" &&
    candidate.parent[0].key === "style"
  ) {
    candidate.node.style({ [candidate.key]: value } as never);
    return;
  }
  const first = candidate.parent[0];
  if (first === undefined) {
    candidate.node.set({ [candidate.key]: value } as never);
    return;
  }
  if (first.kind !== "key") {
    throw new Error("Cannot inject a value without a root property.");
  }
  const parent = cloneAlongPath(
    candidate.node.props[first.key],
    candidate.parent.slice(1),
  );
  if (!isRecordLike(parent)) {
    throw new Error(`Cannot inject ${formatPath(candidate.parent)}.`);
  }
  parent[candidate.key] = value;
  candidate.node.set({ [first.key]: parent } as never);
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

type PathSourceIndex = {
  readonly byPath: ReadonlyMap<
    string,
    readonly AuthorValueVerificationSource[]
  >;
};

function sourceKey(
  capability: OfficialCapabilityName,
  scenarioId: string,
  author: "jsx" | "document",
): string {
  return `${capability}\u0000${scenarioId}\u0000${author}`;
}

function buildPathSourceIndex(
  documents: readonly AuthorValueDocument[],
  sources: readonly AuthorValueVerificationSource[],
): PathSourceIndex {
  const sourcesByKey = new Map(
    sources.map((source) => [
      sourceKey(source.capability, source.scenarioId, source.author),
      source,
    ]),
  );
  const byPath = new Map<string, AuthorValueVerificationSource[]>();
  for (const document of documents) {
    const source = sourcesByKey.get(
      sourceKey(document.capability, document.scenarioId, document.author),
    );
    if (source === undefined) continue;
    const paths = new Set<string>();
    const visit = (node: CommonNode): void => {
      const targets: ActualTarget[] = [];
      collectActualTargets(node.props, [], targets, new Set());
      for (const target of targets) {
        if (target.canonical === undefined) {
          paths.add(formatPath(target.segments));
        }
      }
      for (const child of node.children) {
        if (
          typeof child === "object" &&
          child !== null &&
          "props" in child &&
          "children" in child
        ) {
          visit(child as CommonNode);
        }
      }
    };
    visit(document.document);
    for (const path of paths) {
      const bucket = byPath.get(path);
      if (bucket === undefined) byPath.set(path, [source]);
      else bucket.push(source);
    }
  }
  return { byPath };
}

function sourcesForParent(
  index: PathSourceIndex,
  parent: readonly PathSegment[],
): readonly AuthorValueVerificationSource[] {
  const key = formatPath(parent);
  if (!key.includes("*") && !key.includes("[]")) {
    return index.byPath.get(key) ?? [];
  }
  const sources = new Set<AuthorValueVerificationSource>();
  for (const [path, candidates] of index.byPath) {
    if (matchesPath(parent, parseRootPath(path))) {
      for (const candidate of candidates) sources.add(candidate);
    }
  }
  return [...sources];
}

async function verifyUnusable(
  exemption: Extract<AuthorValueExemption, { type: "unusable" }>,
  path: readonly PathSegment[],
  sources: readonly AuthorValueVerificationSource[],
  harness: AuthorValueExemptionHarness,
): Promise<AuthorValueExemptionFailure | undefined> {
  let foundCandidate = false;
  let resolveAccepted = false;
  let lastError: unknown;
  for (const source of sources) {
    const probe = await createSourceDocument(source);
    const candidates = findInjectionCandidates(probe, path);
    if (candidates.length === 0) continue;
    foundCandidate = true;
    for (let index = 0; index < candidates.length; index += 1) {
      const document = index === 0 ? probe : await createSourceDocument(source);
      const candidate = findInjectionCandidates(document, path)[index];
      if (candidate === undefined) continue;
      try {
        injectValue(candidate, exemption.value);
      } catch (error) {
        lastError = error;
        continue;
      }
      try {
        await harness.resolve(document);
        resolveAccepted = true;
      } catch (error) {
        if (error instanceof BuildError) return undefined;
        lastError = error;
      }
    }
  }
  if (!foundCandidate) {
    return {
      exemption,
      message: `No registered capability scenario authors the parent path of ${JSON.stringify(exemption.path)}.`,
    };
  }
  if (resolveAccepted) {
    return {
      exemption,
      message:
        "The value was accepted during resolve; it is not unusable in the authored context.",
    };
  }
  return {
    exemption,
    message: `The value could not be injected and rejected by resolve${lastError === undefined ? "" : ` (last error: ${describeError(lastError)})`}.`,
  };
}

function describeError(error: unknown): string {
  if (error instanceof Error) return `${error.name}: ${error.message}`;
  return typeof error === "string" ? error : "unknown error";
}

async function verifyDoesNotAffectOutput(
  exemption: Extract<AuthorValueExemption, { type: "does-not-affect-output" }>,
  path: readonly PathSegment[],
  sources: readonly AuthorValueVerificationSource[],
  harness: AuthorValueExemptionHarness,
): Promise<AuthorValueExemptionFailure | undefined> {
  let foundCandidate = false;
  let lastError: unknown;
  for (const source of sources) {
    const base = await createSourceDocument(source);
    const variant = await createSourceDocument(source);
    const variantCandidate = findInjectionCandidates(variant, path)[0];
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

async function verifyOpaque(
  exemption: Extract<AuthorValueExemption, { type: "opaque" }>,
  walked: WalkedSchema,
  observed: DocumentValues,
): Promise<AuthorValueExemptionFailure | undefined> {
  const targets = walked.opaque.filter(
    (target) => target.path === exemption.path,
  );
  if (targets.length === 0) {
    return {
      exemption,
      message: `${JSON.stringify(exemption.path)} is not a z.custom schema path.`,
    };
  }
  const schemas = new Set(targets.map((target) => target.schema));
  for (const schema of schemas) {
    const targetSegments = targets
      .filter((target) => target.schema === schema)
      .map((target) => target.segments);
    let matched = false;
    for (const actual of observed.all) {
      if (
        !targetSegments.some((segments) =>
          matchesPath(segments, actual.segments),
        )
      ) {
        continue;
      }
      try {
        if (schema.safeParse(actual.value).success) {
          matched = true;
          break;
        }
      } catch {
        // A custom parser can throw for an incompatible authored value; try the next value.
      }
    }
    if (!matched) {
      return {
        exemption,
        message: `No registered capability scenario supplies a legal value for the custom schema at ${JSON.stringify(exemption.path)}.`,
      };
    }
  }
  return undefined;
}

/**
 * Verifies exemptions with the only accepted evidence: a typed resolve rejection, an identical
 * emitted package, or a legal custom-schema value in a scenario. Synthetic tests inject their own
 * harness; the capability check uses the real resolve and emit stages.
 */
export async function verifyAuthorValueExemptions(input: {
  readonly roots: readonly AuthorSchemaRoot[];
  readonly documents: readonly AuthorValueDocument[];
  readonly sources: readonly AuthorValueVerificationSource[];
  readonly exemptions: readonly AuthorValueExemption[];
  readonly harness: AuthorValueExemptionHarness;
}): Promise<readonly AuthorValueExemptionFailure[]> {
  const walked = walkAuthorSchema(input.roots);
  const observed = collectDocumentValues(input.documents);
  const pathSources = buildPathSourceIndex(input.documents, input.sources);
  const failures: AuthorValueExemptionFailure[] = [];
  for (const exemption of input.exemptions) {
    if (exemption.reason.trim() === "") continue;
    const path = parseRootPath(exemption.path);
    let failure: AuthorValueExemptionFailure | undefined;
    if (exemption.type === "opaque") {
      failure = await verifyOpaque(exemption, walked, observed);
    } else if (exemption.type === "unusable") {
      failure = await verifyUnusable(
        exemption,
        path,
        sourcesForParent(pathSources, path.slice(0, -1)),
        input.harness,
      );
    } else {
      failure = await verifyDoesNotAffectOutput(
        exemption,
        path,
        sourcesForParent(pathSources, path.slice(0, -1)),
        input.harness,
      );
    }
    if (failure !== undefined) failures.push(failure);
  }
  return failures;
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
