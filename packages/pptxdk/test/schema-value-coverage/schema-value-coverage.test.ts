import assert from "node:assert/strict";

import { BuildError, CommonNode, resolve } from "@officedk/pptxdk";
import {
  officialCapabilityNames,
  type OfficialCapabilityName,
} from "@officedk/pptxdk/capabilities";
import { Deck, Shape, Slide } from "@officedk/pptxdk/react";
import {
  authorSchemaRoots,
  type AuthorSchemaRoot,
} from "@pptxdk/core/author-schema-roots";
import { unzipSync } from "fflate";
import { createElement } from "react";
import { test } from "vitest";
import { z } from "zod";

import type { CapabilityScenario } from "../acceptance/acceptance-runner.ts";
import { emitVerificationPackage } from "../acceptance/value-exemption-emit.ts";
import {
  analyzeAuthorValueCoverage,
  assertAuthorValueCoverage,
  collectAuthorValueDocuments,
  collectAuthorValueVerificationSources,
  enumerateAuthorSchemaValues,
  verifyAuthorValueExemptions,
  type AuthorValueDocument,
  type AuthorValueExemption,
  type AuthorValueExemptionHarness,
  type AuthorValueScenarioRegistry,
  type AuthorValueVerificationSource,
} from "./author-value-coverage.ts";
import { authorValueExemptions } from "./author-value-exemptions.ts";
import { authorValueScenarios } from "./author-value-scenarios.ts";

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

function syntheticSource(
  props: Readonly<Record<string, unknown>>,
  capability: OfficialCapabilityName = "shape",
): AuthorValueVerificationSource {
  return {
    capability,
    scenarioId: "synthetic",
    author: "document",
    create: () => Promise.resolve(new CommonNode("shape", "shape", props)),
  };
}

function packageMap(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  return new Map([["entry.bin", bytes]]);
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
  });

  assert.deepEqual(report.missing, []);
  assert.deepEqual(report.unregisteredOpaque, []);
  assert.deepEqual(report.staleExemptions, []);
  assert.deepEqual(report.unexplainedExemptions, []);
  assert.deepEqual(report.invalidExemptions, []);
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

test("reports stale and unexplained value exemptions separately", () => {
  const schema = z.object({
    mode: z.enum(["a", "b"]),
    nested: z.object({ flag: z.literal(true) }),
  });
  const unexplained: AuthorValueExemption = {
    type: "unusable",
    path: "mode",
    value: "a",
    reason: " ",
  };
  const stale: AuthorValueExemption = {
    type: "unusable",
    path: "removedField",
    value: "b",
    reason: "No longer written",
  };
  const staleOpaque: AuthorValueExemption = {
    type: "opaque",
    path: "removedCustomField",
    reason: "Removed custom schema",
  };
  const report = analyzeAuthorValueCoverage({
    roots: [syntheticRoot("shape", schema)],
    documents: [
      syntheticDocument({ mode: "a", nested: { flag: true } }),
      syntheticDocument({ mode: "b", nested: { flag: true } }),
    ],
    exemptions: [unexplained, stale, staleOpaque],
  });

  assert.deepEqual(report.staleExemptions, [staleOpaque, stale]);
  assert.deepEqual(report.unexplainedExemptions, [unexplained]);
  assert.deepEqual(report.missing, []);
});

test("requires an opaque exemption for opaque custom paths", () => {
  const schema = z.object({ theme: z.custom<{ readonly name: string }>() });
  const input = {
    roots: [syntheticRoot("masters", schema)],
    documents: [syntheticDocument({ theme: { name: "base" } }, "masters")],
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
        type: "opaque",
        path: "theme",
        reason: "Theme object identity is validated separately",
      },
    ],
  });
  assert.deepEqual(registered.unregisteredOpaque, []);
  assert.deepEqual(registered.staleExemptions, []);
});

test("rejects opaque exemptions on enum paths and value exemptions on custom paths", () => {
  const schema = z.object({
    mode: z.enum(["a", "b"]),
    theme: z.custom<{ readonly name: string }>(),
  });
  const opaqueOnEnum: AuthorValueExemption = {
    type: "opaque",
    path: "mode",
    reason: "Wrong node kind",
  };
  const valueOnOpaque: AuthorValueExemption = {
    type: "unusable",
    path: "theme",
    value: "base",
    reason: "Wrong node kind",
  };
  const report = analyzeAuthorValueCoverage({
    roots: [syntheticRoot("masters", schema)],
    documents: [
      syntheticDocument({ mode: "a", theme: { name: "base" } }, "masters"),
    ],
    exemptions: [opaqueOnEnum, valueOnOpaque],
  });

  assert.deepEqual(
    report.invalidExemptions.map((entry) => entry.message),
    [
      "An opaque exemption must target a z.custom path, not an enumerated value path.",
      "An enumerated value exemption cannot target a z.custom path; use an opaque exemption.",
    ],
  );
});

test("verifies unusable exemptions with a typed BuildError and rejects claims when resolve accepts", async () => {
  const schema = z.object({ style: z.object({ mode: z.enum(["a", "b"]) }) });
  const exemption: AuthorValueExemption = {
    type: "unusable",
    path: "style.mode",
    value: "b",
    reason: "Resolve rejects this value",
  };
  const input = {
    roots: [syntheticRoot("shape", schema)],
    documents: [syntheticDocument({ style: { mode: "a" } })],
    sources: [syntheticSource({ style: { mode: "a" } })],
    exemptions: [exemption],
  };
  const accepted = await verifyAuthorValueExemptions({
    ...input,
    harness: {
      resolve: async () => undefined,
      emitPackage: async () => new Uint8Array([1]),
      readPackage: packageMap,
    },
  });
  assert.equal(accepted.length, 1);
  assert.match(accepted[0]!.message, /accepted during resolve/u);

  const rejected = await verifyAuthorValueExemptions({
    ...input,
    harness: {
      resolve: async () => {
        throw new BuildError([
          {
            code: "invalid-prop",
            path: "style.mode",
            message: "rejected",
          } as never,
        ]);
      },
      emitPackage: async () => new Uint8Array([1]),
      readPackage: packageMap,
    },
  });
  assert.deepEqual(rejected, []);
});

test("verifies does-not-affect-output by comparing emitted packages", async () => {
  const schema = z.object({ style: z.object({ mode: z.enum(["a", "b"]) }) });
  const exemption: AuthorValueExemption = {
    type: "does-not-affect-output",
    path: "style.mode",
    value: "b",
    reason: "Ignored by the writer",
  };
  const input = {
    roots: [syntheticRoot("shape", schema)],
    documents: [syntheticDocument({ style: { mode: "a" } })],
    sources: [syntheticSource({ style: { mode: "a" } })],
    exemptions: [exemption],
  };
  let call = 0;
  const different = await verifyAuthorValueExemptions({
    ...input,
    harness: {
      resolve: async () => undefined,
      emitPackage: async () => new Uint8Array([call++]),
      readPackage: packageMap,
    },
  });
  assert.equal(different.length, 1);
  assert.match(different[0]!.message, /changed the written package/u);

  const identical = await verifyAuthorValueExemptions({
    ...input,
    harness: {
      resolve: async () => undefined,
      emitPackage: async () => new Uint8Array([7]),
      readPackage: packageMap,
    },
  });
  assert.deepEqual(identical, []);
});

test("verifies opaque exemptions only when a scenario supplies a legal custom value", async () => {
  const schema = z.object({
    theme: z.custom<{ readonly ok?: boolean }>(
      (value) =>
        typeof value === "object" &&
        value !== null &&
        (value as { readonly ok?: boolean }).ok === true,
    ),
  });
  const exemption: AuthorValueExemption = {
    type: "opaque",
    path: "theme",
    reason: "Opaque theme object",
  };
  const invalid = await verifyAuthorValueExemptions({
    roots: [syntheticRoot("masters", schema)],
    documents: [syntheticDocument({ theme: { ok: false } }, "masters")],
    sources: [],
    exemptions: [exemption],
    harness: {
      resolve: async () => undefined,
      emitPackage: async () => new Uint8Array(),
      readPackage: packageMap,
    },
  });
  assert.equal(invalid.length, 1);
  assert.match(
    invalid[0]!.message,
    /No registered capability scenario supplies a legal value/u,
  );

  const valid = await verifyAuthorValueExemptions({
    roots: [syntheticRoot("masters", schema)],
    documents: [syntheticDocument({ theme: { ok: true } }, "masters")],
    sources: [],
    exemptions: [exemption],
    harness: {
      resolve: async () => undefined,
      emitPackage: async () => new Uint8Array(),
      readPackage: packageMap,
    },
  });
  assert.deepEqual(valid, []);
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

  const sources = collectAuthorValueVerificationSources(["shape"], registry);
  assert.deepEqual(
    sources.map((source) => source.author),
    ["jsx", "document"],
  );
});

test("public author schema roots cover every official capability without checker gaps", async () => {
  const roots = authorSchemaRoots;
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
    officialCapabilityNames,
    authorValueScenarios,
  );
  assertAuthorValueCoverage({
    roots,
    documents,
    exemptions: authorValueExemptions,
  });

  const sources = collectAuthorValueVerificationSources(
    officialCapabilityNames,
    authorValueScenarios,
  );
  const harness: AuthorValueExemptionHarness = {
    resolve: (document) => resolve(document),
    emitPackage: async (document) =>
      emitVerificationPackage(await resolve(document)),
    readPackage: (pptx) => new Map(Object.entries(unzipSync(pptx))),
  };
  const failures = await verifyAuthorValueExemptions({
    roots,
    documents,
    sources,
    exemptions: authorValueExemptions,
    harness,
  });
  assert.deepEqual(failures, []);
});

test("real custom schemas are reported as opaque instead of silently skipped", async () => {
  const report = analyzeAuthorValueCoverage({
    roots: authorSchemaRoots,
    documents: [],
    exemptions: [],
  });
  assert.ok(
    report.unregisteredOpaque.some(
      (entry) => entry.capability === "masters" && entry.path === "theme",
    ),
    "the theme custom schema must surface as an opaque path",
  );
});
