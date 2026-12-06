import assert from "node:assert/strict";

import { BuildError, CommonNode, resolve } from "@officedk/pptxdk";
import {
  officialCapabilityNames,
  type OfficialCapabilityName,
} from "@officedk/pptxdk/capabilities";
import { deck, slide } from "@officedk/pptxdk/vanilla";
import { unzipSync } from "fflate";
import { test } from "vitest";

import { emitVerificationPackage } from "../acceptance/value-exemption-emit.ts";
import { extractPublicTypes } from "../public-type-extractor/extract-public-types.ts";
import type {
  PublicTypeNode,
  PublicTypeRoot,
} from "../public-type-extractor/extract-public-types.ts";
import {
  analyzeAuthorValueCoverage,
  assertAuthorValueCoverage,
  collectAuthorValueDocuments,
  collectAuthorValueVerificationSources,
  enumerateAuthorValueValues,
  verifyAuthorValueExemptions,
  type AuthorValueDocument,
  type AuthorValueExemption,
  type AuthorValueExemptionHarness,
  type AuthorValueScenarioRegistry,
  type AuthorValueVerificationSource,
} from "./author-value-coverage.ts";
import { authorValueExemptions } from "./author-value-exemptions.ts";
import { authorValueScenarios } from "./author-value-scenarios.ts";

let nextSyntheticId = 1;

function literal(value: string | number | boolean): PublicTypeNode {
  return { kind: "literal", typeId: nextSyntheticId++, value };
}

function union(
  typeId: number,
  members: readonly PublicTypeNode[],
): PublicTypeNode {
  return { kind: "union", typeId, members };
}

function objectOf(
  properties: Readonly<Record<string, PublicTypeNode>>,
  optional: readonly string[] = [],
): PublicTypeNode {
  return {
    kind: "object",
    typeId: nextSyntheticId++,
    properties: Object.entries(properties)
      .map(([name, type]) => ({
        name,
        optional: optional.includes(name),
        type,
      }))
      .sort((left, right) => left.name.localeCompare(right.name)),
  };
}

function root(
  capability: OfficialCapabilityName,
  path: string,
  type: PublicTypeNode,
  declaration = "shape",
): PublicTypeRoot {
  return { capability, declaration, path, type };
}

function syntheticDocument(
  props: Readonly<Record<string, unknown>>,
  capability: OfficialCapabilityName = "shape",
  scenarioId = "synthetic",
): AuthorValueDocument {
  return {
    capability,
    scenarioId,
    author: "document",
    document: new CommonNode("shape", "shape", props),
  };
}

function syntheticSource(
  props: Readonly<Record<string, unknown>>,
  capability: OfficialCapabilityName = "shape",
  scenarioId = "synthetic",
): AuthorValueVerificationSource {
  return {
    capability,
    scenarioId,
    author: "document",
    create: () => Promise.resolve(new CommonNode("shape", "shape", props)),
  };
}

function packageMap(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  return new Map([["entry.bin", bytes]]);
}

test("enumerates nested discriminated unions, arrays, records, and shared literals", () => {
  const modeType = union(nextSyntheticId, [literal("a"), literal("b")]);
  const schema = objectOf({
    mode: modeType,
    items: {
      kind: "array",
      typeId: nextSyntheticId++,
      element: union(nextSyntheticId, [
        objectOf({
          kind: literal("first"),
          level: union(nextSyntheticId, [literal("one"), literal("two")]),
        }),
        objectOf({
          kind: literal("second"),
          nested: objectOf({ flag: literal(true) }),
        }),
      ]),
    },
    lookup: {
      kind: "object",
      typeId: nextSyntheticId++,
      properties: [],
      indexValue: objectOf({ unit: literal("pt") }),
    },
  });

  const pairs = enumerateAuthorValueValues([root("shape", "", schema)]).map(
    ({ path, value }) => `${path}=${value}`,
  );

  assert.deepEqual(pairs, [
    'items[].kind="first"',
    'items[].kind="second"',
    'items[].level="one"',
    'items[].level="two"',
    "items[].nested.flag=true",
    'lookup.*.unit="pt"',
    'mode="a"',
    'mode="b"',
  ]);
});

test("passes when documents repeat every declared value, including records", () => {
  const modeType = union(nextSyntheticId, [literal("a"), literal("b")]);
  const schema = objectOf({
    mode: modeType,
    items: {
      kind: "array",
      typeId: nextSyntheticId++,
      element: union(nextSyntheticId, [
        objectOf({
          kind: literal("first"),
          level: union(nextSyntheticId, [literal("one"), literal("two")]),
        }),
        objectOf({ kind: literal("second") }),
      ]),
    },
    lookup: {
      kind: "object",
      typeId: nextSyntheticId++,
      properties: [],
      indexValue: objectOf({ unit: literal("pt") }),
    },
  });

  const report = analyzeAuthorValueCoverage({
    roots: [root("shape", "", schema)],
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
});

test("fails with capability, path, and value for an unexercised enum member", () => {
  const schema = objectOf({
    mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    nested: objectOf({ flag: literal(true) }),
  });
  const input = {
    roots: [root("shape", "", schema)],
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

test("a shared type exempted at one path keeps its requirement at another path", () => {
  const shared = union(nextSyntheticId, [literal("x"), literal("y")]);
  const schema = objectOf({
    enter: objectOf({ count: shared }),
    emphasis: objectOf({ count: shared }),
  });
  const exemption: AuthorValueExemption = {
    type: "unusable",
    path: "enter.count",
    value: "y",
    reason: "Entrance count y is unusable",
  };

  const report = analyzeAuthorValueCoverage({
    roots: [root("motion", "", schema)],
    documents: [
      syntheticDocument(
        { enter: { count: "x" }, emphasis: { count: "x" } },
        "motion",
      ),
    ],
    exemptions: [exemption],
  });

  assert.deepEqual(report.missing, [
    { capability: "motion", path: "emphasis.count", value: '"y"' },
  ]);
});

test("shared types in different top-level roots never borrow coverage from a sibling root", () => {
  const shared = union(nextSyntheticId, [literal("x"), literal("y")]);
  const report = analyzeAuthorValueCoverage({
    roots: [
      root("motion", "enter", objectOf({ type: shared })),
      root("motion", "emphasis", objectOf({ type: shared })),
      root(
        "motion",
        "motion",
        objectOf({
          steps: {
            kind: "array",
            typeId: nextSyntheticId++,
            element: objectOf({
              effects: {
                kind: "array",
                typeId: nextSyntheticId++,
                element: objectOf({ effect: objectOf({ type: shared }) }),
              },
            }),
          },
        }),
      ),
    ],
    documents: [
      syntheticDocument(
        {
          enter: { type: "x" },
          emphasis: { type: "x" },
          motion: { steps: [] },
        },
        "motion",
      ),
      syntheticDocument(
        {
          enter: { type: "x" },
          emphasis: { type: "y" },
          motion: { steps: [] },
        },
        "motion",
      ),
    ],
    exemptions: [
      {
        type: "unusable",
        path: "enter.type",
        value: "y",
        reason: "Only the entrance path rejects repeated effects",
      },
    ],
  });

  assert.deepEqual(report.missing, [
    {
      capability: "motion",
      path: "motion.steps[].effects[].effect.type",
      value: '"x"',
    },
    {
      capability: "motion",
      path: "motion.steps[].effects[].effect.type",
      value: '"y"',
    },
  ]);
});

test("keeps observed values isolated to the capability that authored them", () => {
  const schema = objectOf({
    mode: union(nextSyntheticId, [literal("a"), literal("b")]),
  });
  const report = analyzeAuthorValueCoverage({
    roots: [root("shape", "", schema), root("box", "", schema)],
    documents: [
      syntheticDocument({ mode: "a" }, "box", "box-values"),
      syntheticDocument({ mode: "b" }, "box", "box-values"),
    ],
    exemptions: [],
  });

  assert.deepEqual(report.missing, [
    { capability: "shape", path: "mode", value: '"a"' },
    { capability: "shape", path: "mode", value: '"b"' },
  ]);
});

test("keeps observed values isolated to the declaration kind within one capability", () => {
  const shared = union(nextSyntheticId, [literal("a"), literal("b")]);
  const report = analyzeAuthorValueCoverage({
    roots: [
      root(
        "masters",
        "headerFooter",
        objectOf({ mode: shared }),
        "slide-master",
      ),
      root(
        "masters",
        "headerFooter",
        objectOf({ mode: shared }),
        "slide-layout",
      ),
    ],
    documents: [
      {
        capability: "masters",
        scenarioId: "master-only",
        author: "document",
        document: new CommonNode("slide-master", "slide-master", {
          headerFooter: { mode: "a" },
        }),
      },
      {
        capability: "masters",
        scenarioId: "master-only-b",
        author: "document",
        document: new CommonNode("slide-master", "slide-master", {
          headerFooter: { mode: "b" },
        }),
      },
    ],
    exemptions: [],
  });

  assert.deepEqual(report.missing, [
    { capability: "masters", path: "headerFooter.mode", value: '"a"' },
    { capability: "masters", path: "headerFooter.mode", value: '"b"' },
  ]);
});

test("reports stale and unexplained value exemptions separately", () => {
  const schema = objectOf({
    mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    nested: objectOf({ flag: literal(true) }),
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
    roots: [root("shape", "", schema)],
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

test("requires an opaque exemption for sealed handle paths", () => {
  const schema = objectOf({
    theme: { kind: "opaque", typeId: nextSyntheticId++, handle: "Theme" },
  });
  const input = {
    roots: [root("masters", "", schema)],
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

test("rejects opaque exemptions on enum paths and value exemptions on opaque paths", () => {
  const schema = objectOf({
    mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    theme: { kind: "opaque", typeId: nextSyntheticId++, handle: "Theme" },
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
    roots: [root("masters", "", schema)],
    documents: [
      syntheticDocument({ mode: "a", theme: { name: "base" } }, "masters"),
    ],
    exemptions: [opaqueOnEnum, valueOnOpaque],
  });

  assert.deepEqual(
    report.invalidExemptions.map((entry) => entry.message),
    [
      "An opaque exemption must target a sealed runtime handle, not an enumerated value path.",
      "An enumerated value exemption cannot target an opaque handle; use an opaque exemption.",
    ],
  );
});

test("verifies unusable exemptions with a typed BuildError and rejects claims when resolve accepts", async () => {
  const schema = objectOf({
    style: objectOf({
      mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    }),
  });
  const exemption: AuthorValueExemption = {
    type: "unusable",
    path: "style.mode",
    value: "b",
    reason: "Resolve rejects this value",
  };
  const input = {
    roots: [root("shape", "", schema)],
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

test("rejects an unusable exemption when any earlier candidate is accepted", async () => {
  const schema = objectOf({
    style: objectOf({
      mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    }),
  });
  const exemption: AuthorValueExemption = {
    type: "unusable",
    path: "style.mode",
    value: "b",
    reason: "Resolve rejects this value everywhere",
  };
  const documents = [
    syntheticDocument({ style: { mode: "a" } }, "shape", "first"),
    syntheticDocument({ style: { mode: "a" } }, "shape", "second"),
  ];
  let call = 0;
  const failures = await verifyAuthorValueExemptions({
    roots: [root("shape", "", schema)],
    documents,
    sources: [
      syntheticSource({ style: { mode: "a" } }, "shape", "first"),
      syntheticSource({ style: { mode: "a" } }, "shape", "second"),
    ],
    exemptions: [exemption],
    harness: {
      resolve: async () => {
        call += 1;
        if (call === 2) {
          throw new BuildError([
            {
              code: "invalid-prop",
              path: "style.mode",
              message: "rejected",
            } as never,
          ]);
        }
        return undefined;
      },
      emitPackage: async () => new Uint8Array([1]),
      readPackage: packageMap,
    },
  });

  assert.equal(failures.length, 1);
  assert.match(
    failures[0]!.message,
    /accepted during resolve at first \(document\) candidate#0/u,
  );
});

test("rejects an unusable exemption when a candidate throws a non-BuildError", async () => {
  const schema = objectOf({
    style: objectOf({
      mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    }),
  });
  const exemption: AuthorValueExemption = {
    type: "unusable",
    path: "style.mode",
    value: "b",
    reason: "Resolve rejects this value everywhere",
  };
  let call = 0;
  const failures = await verifyAuthorValueExemptions({
    roots: [root("shape", "", schema)],
    documents: [
      syntheticDocument({ style: { mode: "a" } }, "shape", "first"),
      syntheticDocument({ style: { mode: "a" } }, "shape", "second"),
    ],
    sources: [
      syntheticSource({ style: { mode: "a" } }, "shape", "first"),
      syntheticSource({ style: { mode: "a" } }, "shape", "second"),
    ],
    exemptions: [exemption],
    harness: {
      resolve: async () => {
        call += 1;
        if (call === 1) {
          throw new BuildError([
            {
              code: "invalid-prop",
              path: "style.mode",
              message: "rejected",
            } as never,
          ]);
        }
        throw new TypeError("unexpected crash");
      },
      emitPackage: async () => new Uint8Array([1]),
      readPackage: packageMap,
    },
  });

  assert.equal(failures.length, 1);
  assert.match(failures[0]!.message, /only 1 threw BuildError/u);
  assert.match(failures[0]!.message, /TypeError: unexpected crash/u);
});

test("verifies does-not-affect-output by comparing emitted packages", async () => {
  const schema = objectOf({
    style: objectOf({
      mode: union(nextSyntheticId, [literal("a"), literal("b")]),
    }),
  });
  const exemption: AuthorValueExemption = {
    type: "does-not-affect-output",
    path: "style.mode",
    value: "b",
    reason: "Ignored by the writer",
  };
  const input = {
    roots: [root("shape", "", schema)],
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

test("verifies opaque exemptions only when a scenario supplies a legal handle value", async () => {
  const schema = objectOf({
    createdAt: { kind: "opaque", typeId: nextSyntheticId++, handle: "Date" },
  });
  const exemption: AuthorValueExemption = {
    type: "opaque",
    path: "createdAt",
    reason: "Opaque comment timestamp",
  };
  const invalid = await verifyAuthorValueExemptions({
    roots: [root("comment", "", schema)],
    documents: [syntheticDocument({ createdAt: "2026-01-01" }, "comment")],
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
    /No comment capability scenario supplies a legal Date value/u,
  );

  const valid = await verifyAuthorValueExemptions({
    roots: [root("comment", "", schema)],
    documents: [
      syntheticDocument({ createdAt: new Date("2026-01-01") }, "comment"),
    ],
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
  const scenario = authorValueScenarios.shape[0]!;
  const registry: AuthorValueScenarioRegistry = {
    ...authorValueScenarios,
    shape: [scenario],
  };

  const documents = await collectAuthorValueDocuments(["shape"], registry);
  assert.deepEqual(
    documents.map((document) => document.author),
    ["jsx", "document"],
  );

  const sources = collectAuthorValueVerificationSources(["shape"], registry);
  assert.deepEqual(
    sources.map((source) => source.author),
    ["jsx", "document"],
  );
});

test("public author type extraction covers every capability, hdr, handout formats, and owner motion", async () => {
  const surface = extractPublicTypes();
  const roots = surface.declarations.flatMap(
    (declaration) => declaration.roots,
  );
  for (const capability of officialCapabilityNames) {
    assert.ok(
      roots.some((root) => root.capability === capability),
      `public type roots are missing ${capability}`,
    );
  }

  const values = enumerateAuthorValueValues(roots);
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
    "chart group literals must be enumerated",
  );
  assert.ok(
    values.some(
      (value) =>
        value.capability === "placeholder" &&
        value.path === "placeholders.*.type" &&
        value.value === '"hdr"',
    ),
    "SlideMaster placeholders must enumerate the hdr role",
  );
  assert.ok(
    values.some(
      (value) =>
        value.capability === "footer-placeholder" &&
        value.path === "handoutHeaderFooter.dateTime.format" &&
        value.value === '"datetime13"',
    ),
    "Deck handout header/footer must enumerate every dynamic date format",
  );
  const motionValues = values.filter((value) => value.capability === "motion");
  assert.ok(
    motionValues.some(
      (value) =>
        value.path === "motion.steps[].effects[].effect.type" &&
        value.value === '"repeated-effect"',
    ),
    "master/layout OwnerMotion must enumerate repeated effects",
  );
  assert.ok(
    !surface.declarations
      .find((declaration) => declaration.kind === "slide")
      ?.roots.some((root) => root.path === "motion"),
    "Slide must not expose an owner motion prop",
  );
  for (const kind of ["slide-master", "slide-layout"]) {
    assert.ok(
      surface.declarations
        .find((declaration) => declaration.kind === kind)
        ?.roots.some(
          (root) => root.path === "motion" && root.capability === "motion",
        ),
      `${kind} must expose OwnerMotion`,
    );
  }
  await assert.rejects(
    resolve(
      deck({ width: 640, height: 360 }).append(
        slide({ id: "no-owner-motion", motion: { steps: [] } } as never),
      ),
    ),
    (error: unknown) => error instanceof BuildError,
    "Slide owner motion must be rejected instead of silently ignored",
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
}, 300_000);
