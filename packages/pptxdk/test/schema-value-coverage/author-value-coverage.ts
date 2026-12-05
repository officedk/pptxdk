import assert from "node:assert/strict";

import type { CommonNode } from "@officedk/pptxdk";
import type {
  AuthorSchemaRoot,
  OfficialCapabilityName,
} from "@officedk/pptxdk/capabilities";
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
 * Declares that a schema field does not influence written output, so it needs no scenario value.
 * Paths use the same rendering as coverage failures, with `[]` for arrays and `*` for record entries.
 */
export type AuthorValueExemption = {
  readonly path: string;
  readonly reason: string;
};

export type AuthorValueDocument = {
  readonly capability: OfficialCapabilityName;
  readonly scenarioId: string;
  readonly author: "jsx" | "document";
  readonly document: CommonNode;
};

export type AuthorValueCoverageReport = {
  /** Schema values of enabled capabilities that no registered scenario exercises. */
  readonly missing: readonly AuthorValuePair[];
  /** Opaque `z.custom` paths of enabled capabilities without a write-inconsistency exemption. */
  readonly unregisteredOpaque: readonly AuthorSchemaOpaquePath[];
  /** Exemption paths whose author schema path no longer exists. */
  readonly staleExemptions: readonly AuthorValueExemption[];
  /** Exemption entries without a non-empty reason. */
  readonly unexplainedExemptions: readonly AuthorValueExemption[];
  /** Schema constructs the walker cannot enumerate; these are checker gaps, not author values. */
  readonly unsupported: readonly AuthorSchemaUnsupportedPath[];
};

export type AuthorValueCoverageInput = {
  readonly roots: readonly AuthorSchemaRoot[];
  readonly documents: readonly AuthorValueDocument[];
  readonly exemptions: readonly AuthorValueExemption[];
  /** `undefined` checks every capability; a list is the temporary per-area migration scope. */
  readonly enabledCapabilities: readonly OfficialCapabilityName[] | undefined;
};

type PathSegment =
  | { readonly kind: "key"; readonly key: string }
  | { readonly kind: "item" }
  | { readonly kind: "anyKey" };

type SchemaValueTarget = AuthorValuePair & {
  readonly segments: readonly PathSegment[];
};

type WalkedSchema = {
  readonly values: readonly SchemaValueTarget[];
  readonly opaque: readonly AuthorSchemaOpaquePath[];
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

type SchemaWalkState = {
  readonly capability: OfficialCapabilityName;
  readonly values: SchemaValueTarget[];
  readonly opaque: AuthorSchemaOpaquePath[];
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

function addOpaque(state: SchemaWalkState, path: readonly PathSegment[]): void {
  state.opaque.push({
    capability: state.capability,
    path: formatPath(path),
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
      addOpaque(state, path);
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
  const unique = new Map<string, SchemaValueTarget>();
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
      if (!unique.has(key)) unique.set(key, pair);
    }
  }
  return [...unique.values()]
    .map(({ capability, path, value }) => ({ capability, path, value }))
    .sort(comparePairs);
}

function walkAuthorSchema(roots: readonly AuthorSchemaRoot[]): WalkedSchema {
  const values = new Map<string, SchemaValueTarget>();
  const opaque = new Map<string, AuthorSchemaOpaquePath>();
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

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    return false;
  }
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

type ActualValue = {
  readonly path: readonly PathSegment[];
  readonly value: string;
};

function collectActualValues(
  value: unknown,
  path: readonly PathSegment[],
  values: Map<string, ActualValue>,
  stack: Set<unknown>,
): void {
  if (
    typeof value === "string" ||
    typeof value === "number" ||
    typeof value === "boolean" ||
    typeof value === "bigint" ||
    value === null
  ) {
    const token = canonicalValue(value);
    if (token !== undefined) {
      const formatted = formatPath(path);
      values.set(`${formatted}\u0000${token}`, {
        path,
        value: token,
      });
    }
    return;
  }
  if (Array.isArray(value)) {
    if (stack.has(value)) return;
    stack.add(value);
    try {
      for (const item of value)
        collectActualValues(item, appendItem(path), values, stack);
    } finally {
      stack.delete(value);
    }
    return;
  }
  if (!isPlainRecord(value)) return;
  if (stack.has(value)) return;
  stack.add(value);
  try {
    for (const [key, item] of Object.entries(value)) {
      collectActualValues(item, appendKey(path, key), values, stack);
    }
  } finally {
    stack.delete(value);
  }
}

function collectDocumentValues(
  documents: readonly AuthorValueDocument[],
): Map<string, readonly ActualValue[]> {
  const values = new Map<string, ActualValue>();
  for (const document of documents) {
    const visit = (node: CommonNode): void => {
      collectActualValues(node.props, [], values, new Set());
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
  const byValue = new Map<string, ActualValue[]>();
  for (const value of values.values()) {
    const bucket = byValue.get(value.value);
    if (bucket === undefined) byValue.set(value.value, [value]);
    else bucket.push(value);
  }
  return byValue;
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

/**
 * Compares author schema values against the documents of registered capability scenarios.
 * Exemptions are path-scoped because an author field that never reaches written output is
 * shared by every declaration embedding the same schema.
 */
export function analyzeAuthorValueCoverage(
  input: AuthorValueCoverageInput,
): AuthorValueCoverageReport {
  const walked = walkAuthorSchema(input.roots);
  const enabled =
    input.enabledCapabilities === undefined
      ? undefined
      : new Set(input.enabledCapabilities);
  const exemptionPaths = new Set(
    input.exemptions.map((exemption) => exemption.path),
  );
  const actualByValue = collectDocumentValues(input.documents);

  const missing: AuthorValuePair[] = [];
  for (const target of walked.values) {
    if (enabled !== undefined && !enabled.has(target.capability)) continue;
    if (exemptionPaths.has(target.path)) continue;
    const candidates = actualByValue.get(target.value) ?? [];
    if (
      !candidates.some((candidate) =>
        matchesPath(target.segments, candidate.path),
      )
    ) {
      missing.push({
        capability: target.capability,
        path: target.path,
        value: target.value,
      });
    }
  }

  const unregisteredOpaque = walked.opaque
    .filter(
      (entry) =>
        (enabled === undefined || enabled.has(entry.capability)) &&
        !exemptionPaths.has(entry.path),
    )
    .sort(
      (left, right) =>
        left.capability.localeCompare(right.capability) ||
        left.path.localeCompare(right.path),
    );

  const knownPaths = new Set<string>([
    ...walked.values.map(({ path }) => path),
    ...walked.opaque.map(({ path }) => path),
  ]);
  const staleExemptions = input.exemptions
    .filter((exemption) => !knownPaths.has(exemption.path))
    .sort((left, right) => left.path.localeCompare(right.path));
  const unexplainedExemptions = input.exemptions
    .filter((exemption) => exemption.reason.trim() === "")
    .sort((left, right) => left.path.localeCompare(right.path));

  return {
    missing: missing.sort(comparePairs),
    unregisteredOpaque,
    staleExemptions,
    unexplainedExemptions,
    unsupported: [...walked.unsupported].sort(
      (left, right) =>
        left.capability.localeCompare(right.capability) ||
        left.path.localeCompare(right.path) ||
        left.nodeType.localeCompare(right.nodeType),
    ),
  };
}

function hasCoverageFailures(report: AuthorValueCoverageReport): boolean {
  return (
    report.missing.length > 0 ||
    report.unregisteredOpaque.length > 0 ||
    report.staleExemptions.length > 0 ||
    report.unexplainedExemptions.length > 0 ||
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
      `- opaque schema path: capability ${JSON.stringify(entry.capability)} path ${JSON.stringify(entry.path)} is unenumerable and needs a reasoned exemption`,
    );
  }
  for (const entry of report.staleExemptions) {
    lines.push(
      `- stale exemption: path ${JSON.stringify(entry.path)} no longer exists in any author schema`,
    );
  }
  for (const entry of report.unexplainedExemptions) {
    lines.push(
      `- unexplained exemption: path ${JSON.stringify(entry.path)} must state a reason`,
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
