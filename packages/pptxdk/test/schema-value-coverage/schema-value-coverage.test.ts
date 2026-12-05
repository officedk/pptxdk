import assert from "node:assert/strict";

import { CommonNode } from "@officedk/pptxdk";
import {
  loadAuthorSchemaRoots,
  officialCapabilityNames,
  type AuthorSchemaRoot,
  type OfficialCapabilityName,
} from "@officedk/pptxdk/capabilities";
import { Deck, Shape, Slide } from "@officedk/pptxdk/react";
import { createElement } from "react";
import { test } from "vitest";
import { z } from "zod";

import type { CapabilityScenario } from "../acceptance/acceptance-runner.ts";
import {
  analyzeAuthorValueCoverage,
  assertAuthorValueCoverage,
  collectAuthorValueDocuments,
  enumerateAuthorSchemaValues,
  type AuthorValueDocument,
  type AuthorValueScenarioRegistry,
} from "./author-value-coverage.ts";
import { authorValueExemptions } from "./author-value-exemptions.ts";
import {
  authorValueScenarios,
  enabledAuthorValueCapabilities,
} from "./author-value-scenarios.ts";

function syntheticRoot(
  capability: OfficialCapabilityName,
  schema: z.ZodType,
  path = "",
): AuthorSchemaRoot {
  return { capability, path, schema };
}

function syntheticDocument(
  props: Readonly<Record<string, unknown>>,
  capability: OfficialCapabilityName = "shape",
): AuthorValueDocument {
  return {
    capability,
    scenarioId: "synthetic",
    author: "document",
    document: new CommonNode("shape", "shape", props),
  };
}

test("enumerates nested discriminated unions and every traversable container", () => {
  const schema = z.object({
    mode: z.enum(["a", "b"]),
    items: z.array(
      z.discriminatedUnion("kind", [
        z.object({ kind: z.literal("first"), level: z.enum(["one", "two"]) }),
        z.object({
          kind: z.literal("second"),
          nested: z.object({ flag: z.literal(true) }),
        }),
      ]),
    ),
    lookup: z.record(z.string(), z.object({ unit: z.literal("pt") })),
    pair: z.intersection(
      z.object({ left: z.literal("L") }),
      z.object({ right: z.literal("R") }),
    ),
    transformed: z.enum(["x", "y"]).transform((value) => value),
    maybe: z.enum(["on", "off"]).optional(),
    opaque: z.custom<{ readonly tag: string }>(),
  });

  const pairs = enumerateAuthorSchemaValues([
    syntheticRoot("shape", schema),
  ]).map(({ path, value }) => `${path}=${value}`);

  assert.deepEqual(pairs, [
    'items[].kind="first"',
    'items[].kind="second"',
    'items[].level="one"',
    'items[].level="two"',
    "items[].nested.flag=true",
    'lookup.*.unit="pt"',
    'maybe="off"',
    'maybe="on"',
    'mode="a"',
    'mode="b"',
    'pair.left="L"',
    'pair.right="R"',
    'transformed="x"',
    'transformed="y"',
  ]);
});

test("passes when documents repeat every declared value, including records", () => {
  const schema = z.object({
    mode: z.enum(["a", "b"]),
    items: z.array(
      z.discriminatedUnion("kind", [
        z.object({ kind: z.literal("first"), level: z.enum(["one", "two"]) }),
        z.object({ kind: z.literal("second") }),
      ]),
    ),
    lookup: z.record(z.string(), z.object({ unit: z.literal("pt") })),
  });

  const report = analyzeAuthorValueCoverage({
    roots: [syntheticRoot("shape", schema)],
    documents: [
      syntheticDocument({
        mode: "a",
        items: [{ kind: "first", level: "one" }],
        lookup: { primary: { unit: "pt" } },
      }),
      syntheticDocument({
        mode: "b",
        items: [{ kind: "first", level: "two" }, { kind: "second" }],
      }),
    ],
    exemptions: [],
    enabledCapabilities: ["shape"],
  });

  assert.deepEqual(report.missing, []);
  assert.deepEqual(report.unregisteredOpaque, []);
  assert.deepEqual(report.staleExemptions, []);
  assert.deepEqual(report.unexplainedExemptions, []);
  assert.deepEqual(report.unsupported, []);
});

test("fails with capability, path, and value for an unexercised enum member", () => {
  const schema = z.object({
    mode: z.enum(["a", "b"]),
    nested: z.object({ flag: z.literal(true) }),
  });
  const input = {
    roots: [syntheticRoot("shape", schema)],
    documents: [syntheticDocument({ mode: "a", nested: { flag: true } })],
    exemptions: [],
    enabledCapabilities: ["shape"] as const,
  };

  const report = analyzeAuthorValueCoverage(input);
  assert.deepEqual(report.missing, [
    { capability: "shape", path: "mode", value: '"b"' },
  ]);
  assert.throws(
    () => assertAuthorValueCoverage(input),
    (error: unknown) => {
      assert.match(
        String(error),
        /capability "shape" path "mode" value "b" is never authored/u,
      );
      return true;
    },
  );
});

test("reports stale and unexplained exemptions separately", () => {
  const schema = z.object({ mode: z.enum(["a", "b"]) });
  const report = analyzeAuthorValueCoverage({
    roots: [syntheticRoot("shape", schema)],
    documents: [syntheticDocument({ mode: "a" })],
    exemptions: [
      { path: "mode", reason: " " },
      { path: "removedField", reason: "No longer written" },
    ],
    enabledCapabilities: ["shape"],
  });

  assert.deepEqual(report.staleExemptions, [
    { path: "removedField", reason: "No longer written" },
  ]);
  assert.deepEqual(report.unexplainedExemptions, [
    { path: "mode", reason: " " },
  ]);
  assert.deepEqual(report.missing, []);
});

test("requires a reasoned exemption for opaque custom paths", () => {
  const schema = z.object({ theme: z.custom<{ readonly name: string }>() });
  const input = {
    roots: [syntheticRoot("masters", schema)],
    documents: [syntheticDocument({ theme: { name: "base" } }, "masters")],
    enabledCapabilities: ["masters"] as const,
  };

  const unregistered = analyzeAuthorValueCoverage({
    ...input,
    exemptions: [],
  });
  assert.deepEqual(unregistered.unregisteredOpaque, [
    { capability: "masters", path: "theme" },
  ]);

  const registered = analyzeAuthorValueCoverage({
    ...input,
    exemptions: [
      {
        path: "theme",
        reason: "Theme object identity is validated separately",
      },
    ],
  });
  assert.deepEqual(registered.unregisteredOpaque, []);
  assert.deepEqual(registered.staleExemptions, []);
});

test("only checks enabled capabilities while keeping exemption paths valid everywhere", () => {
  const roots = [
    syntheticRoot("shape", z.object({ kind: z.enum(["rect", "ellipse"]) })),
    syntheticRoot("chart", z.object({ kind: z.enum(["pie", "bar"]) })),
  ];
  const report = analyzeAuthorValueCoverage({
    roots,
    documents: [syntheticDocument({ kind: "rect" })],
    exemptions: [{ path: "kind", reason: "Never written" }],
    enabledCapabilities: [],
  });

  assert.deepEqual(report.missing, []);
  assert.deepEqual(report.staleExemptions, []);
});

test("an undefined scope checks every capability, matching the final global gate", () => {
  const report = analyzeAuthorValueCoverage({
    roots: [
      syntheticRoot("shape", z.object({ kind: z.enum(["rect", "ellipse"]) })),
      syntheticRoot("chart", z.object({ kind: z.enum(["pie", "bar"]) })),
    ],
    documents: [syntheticDocument({ kind: "rect" })],
    exemptions: [],
    enabledCapabilities: undefined,
  });

  assert.deepEqual(report.missing, [
    { capability: "chart", path: "kind", value: '"bar"' },
    { capability: "chart", path: "kind", value: '"pie"' },
    { capability: "shape", path: "kind", value: '"ellipse"' },
  ]);
});

test("constructs both author entries for a registered scenario without resolving or emitting", async () => {
  const scenario: CapabilityScenario = {
    id: "synthetic-coverage-scenario",
    capability: "shape",
    description: "Synthetic document construction check",
    visualCheckpoints: [],
    nativeCheckpoints: [],
    jsx: () =>
      createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "synthetic" },
          createElement(Shape, {
            id: "box",
            style: {
              position: "absolute",
              left: 0,
              top: 0,
              width: 20,
              height: 20,
            },
          }),
        ),
      ),
    document: () => new CommonNode("shape", "shape", { id: "box" }),
    assert() {},
  };
  const registry: AuthorValueScenarioRegistry = {
    ...authorValueScenarios,
    shape: [scenario],
  };

  const documents = await collectAuthorValueDocuments(["shape"], registry);
  assert.deepEqual(
    documents.map((document) => document.author),
    ["jsx", "document"],
  );
  assert.equal(documents[0]?.document.kind, "deck");
  assert.equal(documents[1]?.document.kind, "shape");
});

test("public author schema roots cover every official capability without checker gaps", async () => {
  const roots = await loadAuthorSchemaRoots();
  for (const capability of officialCapabilityNames) {
    assert.ok(
      roots.some((root) => root.capability === capability),
      `author schema roots are missing ${capability}`,
    );
  }

  const values = enumerateAuthorSchemaValues(roots);
  assert.ok(
    values.some(
      (value) =>
        value.capability === "chart" &&
        value.path === "groups[].split.kind" &&
        value.value === '"auto"',
    ),
    "chart group discriminated union values must be enumerated",
  );
  assert.ok(
    values.some(
      (value) =>
        value.capability === "chart" &&
        value.path === "groups[].filled" &&
        value.value === "true",
    ),
    "chart group literals hidden behind the declaration transform must be enumerated",
  );

  const documents = await collectAuthorValueDocuments(
    enabledAuthorValueCapabilities,
    authorValueScenarios,
  );
  assertAuthorValueCoverage({
    roots,
    documents,
    exemptions: authorValueExemptions,
    enabledCapabilities: enabledAuthorValueCapabilities,
  });
});

test("real custom schemas are reported as opaque instead of silently skipped", async () => {
  const report = analyzeAuthorValueCoverage({
    roots: await loadAuthorSchemaRoots(),
    documents: [],
    exemptions: [],
    enabledCapabilities: ["masters"],
  });
  assert.ok(
    report.unregisteredOpaque.some(
      (entry) => entry.capability === "masters" && entry.path === "theme",
    ),
    "the theme custom schema must surface as an opaque path",
  );
});
