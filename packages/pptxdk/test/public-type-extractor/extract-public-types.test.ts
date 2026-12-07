import assert from "node:assert/strict";
import { fileURLToPath } from "node:url";

import { test } from "vitest";

import {
  extractPublicTypeFromSource,
  extractPublicTypes,
  publicTopLevelFields,
  UnsupportedPublicTypeError,
  type PublicTypeNode,
} from "./extract-public-types.ts";

function collectLiteralValues(node: PublicTypeNode, values: string[]): void {
  switch (node.kind) {
    case "literal":
      values.push(String(node.value));
      return;
    case "union":
      for (const member of node.members) collectLiteralValues(member, values);
      return;
    case "object":
      for (const property of node.properties) {
        collectLiteralValues(property.type, values);
      }
      if (node.indexValue !== undefined) {
        collectLiteralValues(node.indexValue, values);
      }
      return;
    case "array":
      collectLiteralValues(node.element, values);
      return;
    case "tuple":
      for (const element of node.elements) {
        collectLiteralValues(element.type, values);
      }
      return;
    case "scalar":
    case "null":
    case "never":
    case "opaque":
    case "cycle":
      return;
  }
}

test("extracts every registered public declaration and option type", () => {
  const surface = extractPublicTypes();
  assert.equal(surface.declarations.length, 29);
  assert.equal(surface.options.length, 25);

  const slide = surface.declarations.find(
    (declaration) => declaration.kind === "slide",
  );
  assert.ok(slide?.react !== undefined && slide.vanilla !== undefined);
  const slideFields = publicTopLevelFields(slide.react.props).map(
    (field) => field.name,
  );
  assert.ok(!slideFields.includes("motion"), "Slide must not expose motion");
  assert.ok(slideFields.includes("placeholders"));

  for (const declaration of surface.declarations) {
    if (declaration.react === undefined || declaration.vanilla === undefined) {
      continue;
    }
    const reactFields = publicTopLevelFields(declaration.react.props)
      .map((field) => field.name)
      .filter((name) => name !== "children" && name !== "key")
      .sort();
    const vanillaFields = publicTopLevelFields(declaration.vanilla.props)
      .map((field) => field.name)
      .filter((name) => name !== "children" && name !== "key")
      .sort();
    assert.deepEqual(
      reactFields,
      vanillaFields,
      `React and Vanilla props diverged for ${declaration.kind}`,
    );
  }

  const master = surface.declarations.find(
    (declaration) => declaration.kind === "slide-master",
  );
  const placeholders = master?.roots.find(
    (root) => root.path === "placeholders",
  );
  assert.ok(placeholders);
  const placeholderValues: string[] = [];
  collectLiteralValues(placeholders.type, placeholderValues);
  assert.ok(placeholderValues.includes("hdr"));
  assert.equal(placeholders.type.kind, "object");
  if (
    placeholders.type.kind === "object" &&
    placeholders.type.indexValue?.kind === "object"
  ) {
    const roleProp = placeholders.type.indexValue.properties.find(
      (property) => property.name === "type",
    );
    assert.ok(roleProp);
    const masterRoleValues: string[] = [];
    collectLiteralValues(roleProp.type, masterRoleValues);
    assert.deepEqual(masterRoleValues.sort(), [
      "body",
      "dt",
      "ftr",
      "hdr",
      "sldNum",
      "title",
    ]);
  }

  const deck = surface.declarations.find(
    (declaration) => declaration.kind === "deck",
  );
  const handout = deck?.roots.find(
    (root) => root.path === "handoutHeaderFooter",
  );
  assert.ok(handout);
  const handoutValues: string[] = [];
  collectLiteralValues(handout.type, handoutValues);
  assert.ok(handoutValues.includes("datetime13"));
  assert.ok(handoutValues.includes("datetimeFigureOut"));
});

test("fails closed on any, unknown, symbol, unsupported template, and type parameters", () => {
  const cases: readonly {
    readonly source: string;
    readonly path: string;
    readonly flagName: string;
  }[] = [
    {
      source: "export type Target = { leak: any };",
      path: "leak",
      flagName: "Any",
    },
    {
      source: "export type Target = { unk: unknown };",
      path: "unk",
      flagName: "Unknown",
    },
    {
      source: "export type Target = { sym: symbol };",
      path: "sym",
      flagName: "ESSymbol",
    },
    {
      source: "export type Target = { tpl: `foo-${string}-${string}` };",
      path: "tpl",
      flagName: "TemplateLiteral",
    },
    {
      source: "export interface Target<T> { item: T }",
      path: "item",
      flagName: "TypeParameter",
    },
  ];

  for (const testCase of cases) {
    assert.throws(
      () => extractPublicTypeFromSource(testCase.source),
      (error: unknown) => {
        assert.ok(error instanceof UnsupportedPublicTypeError);
        assert.equal(error.path, testCase.path);
        assert.equal(error.flagName, testCase.flagName);
        return true;
      },
      testCase.source,
    );
  }
});

test("recursive types terminate with a cycle node without swallowing sibling shared enums", () => {
  const recursive = extractPublicTypeFromSource(
    "export type RecursiveMenu = { label: 'a' | 'b'; child?: RecursiveMenu };",
    "RecursiveMenu",
  );
  assert.equal(recursive.kind, "object");
  if (recursive.kind !== "object") return;
  const label = recursive.properties.find(
    (property) => property.name === "label",
  );
  const child = recursive.properties.find(
    (property) => property.name === "child",
  );
  assert.ok(label?.type.kind === "union");
  assert.deepEqual(
    label.type.kind === "union"
      ? label.type.members.map((member) =>
          member.kind === "literal" ? member.value : member.kind,
        )
      : [],
    ["a", "b"],
  );
  assert.deepEqual(child?.type, {
    kind: "cycle",
    targetTypeId: recursive.typeId,
  });

  const shared = extractPublicTypeFromSource(
    "export type SharedEnum = 'x' | 'y'; export type Shared = { primary: SharedEnum; secondary: SharedEnum };",
    "Shared",
  );
  assert.equal(shared.kind, "object");
  if (shared.kind !== "object") return;
  const primary = shared.properties.find(
    (property) => property.name === "primary",
  );
  const secondary = shared.properties.find(
    (property) => property.name === "secondary",
  );
  assert.ok(primary?.type.kind === "union");
  assert.ok(secondary?.type.kind === "union");
  assert.equal(
    primary.type.kind === "union" ? primary.type.typeId : undefined,
    secondary.type.kind === "union" ? secondary.type.typeId : undefined,
  );
  assert.notEqual(primary.type.kind, "cycle");
  assert.notEqual(secondary.type.kind, "cycle");
});

function assertDeepFrozen(
  value: unknown,
  seen = new WeakSet<object>(),
  path = "surface",
): void {
  if (typeof value !== "object" || value === null) return;
  if (seen.has(value)) return;
  seen.add(value);
  assert.ok(Object.isFrozen(value), `${path} must be frozen`);
  for (const [key, child] of Object.entries(value)) {
    assertDeepFrozen(child, seen, `${path}.${key}`);
  }
}

test("memoizes the extracted surface per package root and freezes it deeply", () => {
  const first = extractPublicTypes();
  const started = performance.now();
  const second = extractPublicTypes();
  const packageRoot = fileURLToPath(new URL("../../", import.meta.url));
  const third = extractPublicTypes({ packageRoot });
  const cacheHitMs = performance.now() - started;

  assert.equal(
    second,
    first,
    "repeated extraction must return the cached instance",
  );
  assert.equal(
    third,
    first,
    "equivalent packageRoot parameter must hit the same memoized entry",
  );
  assert.ok(
    cacheHitMs < 1_000,
    `memoized extraction should not restart typescript-7, took ${Math.round(cacheHitMs)}ms`,
  );
  assertDeepFrozen(first);

  const declaration = first.declarations[0]!;
  assert.throws(() => {
    (declaration as { kind: string }).kind = "mutated";
  }, TypeError);
  assert.throws(() => {
    (first.declarations as unknown as unknown[]).push(declaration);
  }, TypeError);
  assert.throws(() => {
    (
      first.declarations[0]!.react!.props.properties as unknown as {
        name: string;
      }[]
    )[0]!.name = "mutated";
  }, TypeError);
  assert.throws(() => {
    (first.options as unknown as unknown[]).pop();
  }, TypeError);
  assert.equal(first.declarations[0]!.kind, declaration.kind);
});
