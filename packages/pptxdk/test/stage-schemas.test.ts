import assert from "node:assert/strict";

import {
  emit,
  resolve,
  BuildError,
  build,
  buildDiagnosticSchema,
  buildOptionsSchema,
  codegenDiagnosticSchema,
  emitOptionsSchema,
  extensionSchema,
  fontEmbeddingModeSchema,
  formatBaseline,
  formatBaselineSchema,
  previewErrorSchema,
  previewPlaceholderSchema,
  resolveOptionsSchema,
  targetNameSchema,
  targetSchema,
  targets,
  preview as rootPreview,
} from "@officedk/pptxdk";
import {
  createImporter,
  officialCapabilityNameSchema,
  officialCapabilityNames,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  buildFromSource,
  buildFromSourceOptionsSchema,
  bundledFonts,
  exportNameSchema,
  nodeBuildOptionsSchema,
  nodePreviewOptionsSchema,
  nodeResolveOptionsSchema,
  previewFromSource,
  previewFromSourceOptionsSchema,
  previewPng,
  resolve as nodeResolve,
  build as nodeBuild,
  resolveFromSource,
  resolveFromSourceOptionsSchema,
  systemFonts,
} from "@officedk/pptxdk/node";
import {
  paint,
  paintOptionsSchema,
  preview,
  previewErrorSchema as previewSubpathErrorSchema,
  previewOptionsSchema,
  previewPageNumberSchema,
  previewPagesSchema,
  previewPlaceholderSchema as previewSubpathPlaceholderSchema,
  screenGeometrySchema,
  screenPointSchema,
} from "@officedk/pptxdk/preview";
import { deck, slide } from "@officedk/pptxdk/vanilla";
import {
  buildDiagnosticSchema as coreBuildDiagnosticSchema,
  emitOptionsSchema as coreEmitOptionsSchema,
  extensionSchema as coreExtensionSchema,
  fontEmbeddingModeSchema as coreFontEmbeddingModeSchema,
  formatBaselineSchema as coreFormatBaselineSchema,
  previewErrorSchema as corePreviewErrorSchema,
  previewPlaceholderSchema as corePreviewPlaceholderSchema,
  targetNameSchema as coreTargetNameSchema,
  targetSchema as coreTargetSchema,
} from "@pptxdk/core/kernel";
import { validateOptions } from "@pptxdk/core/stages";
import {
  paintOptionsSchema as pkgPaintOptionsSchema,
  previewErrorSchema as pkgPreviewErrorSchema,
  previewPageNumberSchema as pkgPreviewPageNumberSchema,
  previewPagesSchema as pkgPreviewPagesSchema,
  previewPlaceholderSchema as pkgPreviewPlaceholderSchema,
  screenGeometrySchema as pkgScreenGeometrySchema,
  screenPointSchema as pkgScreenPointSchema,
  validatePaintOptions,
} from "@pptxdk/preview";
import { describe, it } from "vitest";

describe("stage option schemas (core + emit)", () => {
  it.each([
    [
      "referenceDate",
      Object.defineProperty({}, "referenceDate", { value: "bad" }),
    ],
    ["useSystemFonts", Object.create({ useSystemFonts: "bad" })],
    ["fonts", Object.create({ fonts: "bad" })],
  ] as const)(
    "reports the invalid %s option before loading source",
    async (field, options) => {
      await assert.rejects(
        resolveFromSource("missing.ts", options),
        (error) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (diagnostic) =>
              diagnostic.code === "invalid-options" &&
              diagnostic.path === `resolve.${field}` &&
              diagnostic.field === field,
          ),
      );
    },
  );

  it("identifies invalid font selection options before loading source", async () => {
    for (const stage of [resolveFromSource, previewFromSource]) {
      await assert.rejects(
        stage("missing.ts", { useSystemFonts: "false" } as never),
        (error) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (d) =>
              d.code === "invalid-options" &&
              d.path === "resolve.useSystemFonts" &&
              d.field === "useSystemFonts" &&
              d.expected === "boolean",
          ),
      );
    }
  });

  it("rejects non-string capability names even when their values cannot be serialized", async () => {
    const circular: unknown[] = [];
    circular.push(circular);
    for (const value of [1n, circular]) {
      await assert.rejects(
        selectCapabilities([value as never]),
        (error) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (d) =>
              d.code === "invalid-options" &&
              d.path === "build.capabilities[0]" &&
              d.field === "capabilities",
          ),
      );
    }
  });

  it("exposes shared stage option schemas across @pptxdk/core and @officedk/pptxdk", () => {
    assert.equal(formatBaselineSchema, coreFormatBaselineSchema);
    assert.equal(extensionSchema, coreExtensionSchema);
    assert.equal(fontEmbeddingModeSchema, coreFontEmbeddingModeSchema);
    assert.equal(targetSchema, coreTargetSchema);
    assert.equal(targetNameSchema, coreTargetNameSchema);
    assert.equal(emitOptionsSchema, coreEmitOptionsSchema);
    assert.equal(buildDiagnosticSchema, coreBuildDiagnosticSchema);
    assert.equal(previewErrorSchema, corePreviewErrorSchema);
    assert.equal(previewPlaceholderSchema, corePreviewPlaceholderSchema);

    for (const mode of ["full", "subset"]) {
      assert.equal(fontEmbeddingModeSchema.safeParse(mode).success, true);
    }
    assert.equal(fontEmbeddingModeSchema.safeParse("none").success, false);
    for (const targetName of ["transitional", "baseline-only"]) {
      assert.equal(targetNameSchema.safeParse(targetName).success, true);
    }
    assert.equal(targetNameSchema.safeParse("strict").success, false);
    for (const extension of ["p14", "p159", "c15"]) {
      assert.equal(extensionSchema.safeParse(extension).success, true);
    }
    assert.equal(extensionSchema.safeParse("p16").success, false);
    assert.equal(formatBaselineSchema.safeParse(formatBaseline).success, true);
    assert.equal(formatBaselineSchema.safeParse("Strict").success, false);
    assert.equal(targetSchema.safeParse(targets.transitional).success, true);
    assert.equal(targetSchema.safeParse(targets.baselineOnly).success, true);
    assert.equal(
      buildDiagnosticSchema.safeParse({
        code: "invalid-options",
        path: "build",
        message: "Build options must be an object",
      }).success,
      true,
    );
    const invalidProperty = {
      code: "invalid-prop",
      path: "deck/slide[1]/comment[1]",
      field: "author",
      message: "Invalid author",
    };
    assert.equal(
      buildDiagnosticSchema.safeParse(invalidProperty).success,
      true,
    );
    assert.equal(
      buildDiagnosticSchema.safeParse({
        ...invalidProperty,
        reason: "invalid-data-labels",
      }).success,
      false,
    );
    assert.equal(
      buildDiagnosticSchema.safeParse({
        severity: "warning",
        path: "deck/slide[1]",
        code: "overflow",
        message: "Object exceeds slide bounds",
      }).success,
      false,
    );
    assert.equal(
      codegenDiagnosticSchema.safeParse({
        code: "unsupported-declaration",
        path: "deck/slide[1]/custom[1]",
        message: "Unsupported node",
        declaration: "custom",
      }).success,
      true,
    );
  });

  it("validates resolve options via schema with exact BuildError codes and paths", async () => {
    const doc = deck({ width: 320, height: 180 }).append(slide({ id: "s1" }));

    for (const invalidOptions of [null, [], "bad"]) {
      await assert.rejects(
        async () => resolve(doc, invalidOptions as never),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === "resolve" &&
          error.diagnostics[0]?.code === "invalid-options",
      );
    }

    await assert.rejects(
      async () => resolve(doc, { target: targets.baselineOnly } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );

    await assert.rejects(
      async () => resolve(doc, { signal: "not-a-signal" } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve.signal" &&
        error.diagnostics[0]?.code === "invalid-options",
    );

    const controller = new AbortController();
    const resolution = await resolve(doc, { signal: controller.signal });
    assert.equal(resolution.report.slides.length, 1);
  });

  it("validates emit/build options and targets via schema with exact BuildError codes and paths", async () => {
    const doc = deck({ width: 320, height: 180 }).append(slide({ id: "s1" }));
    const resolution = await resolve(doc);

    const cases: readonly {
      readonly input: unknown;
      readonly path: string;
      readonly code: string;
    }[] = [
      { input: null, path: "build", code: "invalid-options" },
      { input: [], path: "build", code: "invalid-options" },
      { input: { extra: true }, path: "build", code: "unknown-prop" },
      {
        input: { embedFonts: "partial" },
        path: "build.embedFonts",
        code: "target-violation",
      },
      {
        input: { signal: {} },
        path: "build.signal",
        code: "invalid-options",
      },
      {
        input: { target: null },
        path: "build.target",
        code: "invalid-options",
      },
      {
        input: {
          target: { name: "   ", format: formatBaseline, extensions: [] },
        },
        path: "build.target",
        code: "invalid-options",
      },
      {
        input: {
          target: {
            name: "extra",
            format: formatBaseline,
            extensions: [],
            unexpected: true,
          },
        },
        path: "build.target",
        code: "unknown-prop",
      },
      {
        input: {
          target: { name: "strict", format: "Strict", extensions: [] },
        },
        path: "build.target",
        code: "invalid-options",
      },
      {
        input: {
          target: {
            name: "bad-ext-type",
            format: formatBaseline,
            extensions: "p14",
          },
        },
        path: "build.target",
        code: "invalid-options",
      },
      {
        input: {
          target: {
            name: "bad-ext",
            format: formatBaseline,
            extensions: ["p99"],
          },
        },
        path: "build.target",
        code: "target-violation",
      },
      {
        input: {
          target: {
            name: "dup-ext",
            format: formatBaseline,
            extensions: ["p14", "p14"],
          },
        },
        path: "build.target",
        code: "target-violation",
      },
    ];

    for (const testCase of cases) {
      assert.throws(
        () => validateOptions(testCase.input as never),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === testCase.path &&
          error.diagnostics[0]?.code === testCase.code,
        `Expected ${testCase.path} [${testCase.code}]`,
      );
      await assert.rejects(
        async () => emit(resolution, testCase.input as never),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === testCase.path &&
          error.diagnostics[0]?.code === testCase.code,
      );
    }

    const normalizedDefault = validateOptions({});
    assert.equal(normalizedDefault, targets.transitional);

    const normalizedCustom = validateOptions({
      target: {
        name: "custom-p14",
        format: formatBaseline,
        extensions: ["p14"],
      },
      embedFonts: "subset",
    });
    assert.equal(Object.isFrozen(normalizedCustom), true);
    assert.equal(Object.isFrozen(normalizedCustom.extensions), true);
    assert.deepEqual(normalizedCustom, {
      name: "custom-p14",
      format: formatBaseline,
      extensions: ["p14"],
    });
  });
});

describe("preview schemas", () => {
  it("exposes preview schemas across @pptxdk/preview and @officedk/pptxdk/preview", async () => {
    assert.equal(previewPageNumberSchema, pkgPreviewPageNumberSchema);
    assert.equal(previewPagesSchema, pkgPreviewPagesSchema);
    assert.equal(paintOptionsSchema, pkgPaintOptionsSchema);
    assert(
      previewOptionsSchema.safeParse({ capabilities: [], pages: [] }).success,
    );
    assert.equal(previewSubpathErrorSchema, pkgPreviewErrorSchema);
    assert.equal(previewSubpathPlaceholderSchema, pkgPreviewPlaceholderSchema);
    assert.equal(screenPointSchema, pkgScreenPointSchema);
    assert.equal(screenGeometrySchema, pkgScreenGeometrySchema);

    assert.equal(previewPageNumberSchema.safeParse(1).success, true);
    assert.equal(previewPageNumberSchema.safeParse(0).success, false);
    assert.equal(previewPageNumberSchema.safeParse(-1).success, false);
    assert.equal(previewPageNumberSchema.safeParse(1.5).success, false);
    assert.equal(
      previewPageNumberSchema.safeParse(Number.MAX_SAFE_INTEGER + 1).success,
      false,
    );
    assert.equal(previewPagesSchema.safeParse([]).success, true);
    assert.equal(previewPagesSchema.safeParse([1, 3]).success, true);
    assert.equal(
      previewErrorSchema.safeParse({
        code: "preview-missing-font",
        path: "deck/slide[1]/text[t1]",
        message: "Font MissingFont 400 normal has no resource",
        font: { family: "MissingFont", weight: 400, style: "normal" },
      }).success,
      true,
    );
    assert.equal(
      previewErrorSchema.safeParse({
        severity: "error",
        page: 1,
        path: "deck/slide[1]/shape[a]",
        message: "Unsupported",
      }).success,
      false,
    );
    assert.equal(
      previewPlaceholderSchema.safeParse({
        id: "img1",
        path: "deck/slide[1]/image[img1]",
        url: "https://example.com/photo.png",
      }).success,
      true,
    );
    assert.equal(
      screenGeometrySchema.safeParse({
        corners: [
          { x: 0, y: 0 },
          { x: 10, y: 0 },
          { x: 10, y: 10 },
          { x: 0, y: 10 },
        ],
        screenBox: { x: 0, y: 0, width: 10, height: 10 },
      }).success,
      true,
    );

    const doc = deck({ width: 320, height: 180 }).append(slide({ id: "s1" }));
    const resolution = await resolve(doc);
    assert.equal(resolution.report.evidence, "generation");
    assert.equal(resolution.slides.length, 1);
    assert.equal(resolution.slide("s1").id, "s1");

    const built = await build(doc);
    assert.equal(built.report.evidence, "generation");
    assert.equal(built.slides.length, 1);
    assert.equal(built.slide("s1").id, "s1");

    const previewed = await preview(doc);
    assert.equal(previewed.pages.length, 1);
    assert.deepEqual(previewed.pages[0]?.errors, []);
    assert.deepEqual(previewed.pages[0]?.placeholders, []);
    assert.equal(previewed.slide("s1").id, "s1");
  });

  it("validates paint and preview options including invalid pages, non-object options, and empty pages", async () => {
    const doc = deck({ width: 320, height: 180 }).append(slide({ id: "s1" }));
    const resolution = await resolve(doc);

    for (const invalidPages of [[0], [-1], [1.5], [Number.NaN], "1"]) {
      assert.throws(
        () => validatePaintOptions({ pages: invalidPages }),
        RangeError,
      );
      await assert.rejects(
        async () => paint(resolution, { pages: invalidPages as never }),
        RangeError,
      );
      await assert.rejects(
        () => preview(doc, { pages: invalidPages as never }),
        RangeError,
      );
    }

    for (const badOptions of [null, [], { unknown: true }, { signal: "bad" }]) {
      assert.throws(() => validatePaintOptions(badOptions), TypeError);
      await assert.rejects(
        async () => paint(resolution, badOptions as never),
        TypeError,
      );
    }
    for (const badPreviewOptions of [null, [], { signal: "bad" }]) {
      await assert.rejects(
        () => preview(doc, badPreviewOptions as never),
        TypeError,
      );
    }
    await assert.rejects(
      () => preview(doc, { unknown: true } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "unknown-prop" &&
        error.diagnostics[0]?.prop === "unknown",
    );

    const emptyPaint = await paint(resolution, { pages: [] });
    assert.equal(emptyPaint.pages.length, 0);

    const emptyPreview = await preview(doc, { pages: [] });
    assert.equal(emptyPreview.pages.length, 0);

    const inheritedEmpty = await preview(
      doc,
      Object.create({ pages: [] }) as never,
    );
    assert.equal(inheritedEmpty.pages.length, 0);
    const nonEnumEmpty = await preview(
      doc,
      Object.defineProperty({}, "pages", { value: [] }) as never,
    );
    assert.equal(nonEnumEmpty.pages.length, 0);
  });
});

describe("@officedk/pptxdk and @officedk/pptxdk/node schemas", () => {
  it("exposes and validates trimmed build/resolve schemas in @officedk/pptxdk", async () => {
    for (const capabilityName of officialCapabilityNames) {
      assert.equal(
        officialCapabilityNameSchema.safeParse(capabilityName).success,
        true,
      );
    }
    assert.equal(
      officialCapabilityNameSchema.safeParse("unknown").success,
      false,
    );
    assert.equal(
      resolveOptionsSchema.safeParse({
        capabilities: ["shape"],
        fonts: [() => undefined],
      }).success,
      true,
    );
    assert.equal(
      resolveOptionsSchema.safeParse({ useSystemFonts: true }).success,
      false,
    );
    assert.equal(
      resolveOptionsSchema.safeParse({ fonts: "bad" }).success,
      false,
    );
    assert.equal(
      resolveOptionsSchema.safeParse({
        capabilities: ["shape"],
        target: targets.baselineOnly,
      }).success,
      false,
    );
    assert.equal(
      buildOptionsSchema.safeParse({
        capabilities: ["shape"],
        embedFonts: "subset",
        target: targets.baselineOnly,
        fonts: [() => undefined],
      }).success,
      true,
    );
    assert.equal(
      buildOptionsSchema.safeParse({ useSystemFonts: true }).success,
      false,
    );
    assert.equal(
      previewOptionsSchema.safeParse({
        pages: [1],
        fonts: [() => undefined],
      }).success,
      true,
    );
    assert.equal(
      previewOptionsSchema.safeParse({ useSystemFonts: true }).success,
      false,
    );

    const doc = deck({ width: 320, height: 180 }).append(slide({ id: "s1" }));

    await assert.rejects(
      () => resolve(doc, null as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "invalid-options",
    );
    await assert.rejects(
      () =>
        resolve(doc, {
          capabilities: ["shape"],
          target: targets.baselineOnly,
        } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    await assert.rejects(
      () => resolve(doc, { capabilities: "shape" } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build.capabilities" &&
        error.diagnostics[0]?.code === "invalid-options",
    );
    await assert.rejects(
      () => resolve(doc, { capabilities: ["unknown"] } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build.capabilities[0]" &&
        error.diagnostics[0]?.code === "missing-capability",
    );

    await assert.rejects(
      () => resolve(doc, { useSystemFonts: true } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    await assert.rejects(
      () => resolve(doc, { fonts: "bad" } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve.fonts" &&
        error.diagnostics[0]?.code === "invalid-options" &&
        error.diagnostics[0]?.field === "fonts",
    );
    await assert.rejects(
      () => build(doc, { useSystemFonts: true } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    await assert.rejects(
      () => preview(doc, { useSystemFonts: true } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "unknown-prop" &&
        error.diagnostics[0]?.prop === "useSystemFonts",
    );
    await assert.rejects(
      () => build(doc, null as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build" &&
        error.diagnostics[0]?.code === "invalid-options",
    );
    await assert.rejects(
      () =>
        build(doc, {
          capabilities: ["shape"],
          extra: true,
        } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    await assert.rejects(
      () =>
        build(doc, {
          capabilities: ["shape"],
          embedFonts: "bad",
        } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build.embedFonts" &&
        error.diagnostics[0]?.code === "target-violation",
    );
    await assert.rejects(
      () => resolve(doc, Object.create({ extra: 1 }) as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "resolve" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    await assert.rejects(
      () => build(doc, Object.create({ extra: 1 }) as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build" &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    for (const runPreviewFn of [preview, rootPreview]) {
      await assert.rejects(
        () => runPreviewFn(doc, Object.create({ extra: 1 }) as never),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === "resolve" &&
          error.diagnostics[0]?.code === "unknown-prop" &&
          error.diagnostics[0]?.prop === "extra",
      );
      await assert.rejects(
        () => runPreviewFn(doc, Object.create({ pages: [0] }) as never),
        RangeError,
      );
      await assert.rejects(
        () =>
          runPreviewFn(
            doc,
            Object.defineProperty({}, "pages", { value: [0] }) as never,
          ),
        RangeError,
      );
      await assert.rejects(
        () => runPreviewFn(doc, Object.create({ signal: "bad" }) as never),
        TypeError,
      );
      await assert.rejects(
        () =>
          runPreviewFn(
            doc,
            Object.defineProperty({}, "signal", { value: "bad" }) as never,
          ),
        TypeError,
      );
      await assert.rejects(
        () => runPreviewFn(doc, Object.create({ fonts: "bad" }) as never),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === "resolve.fonts" &&
          error.diagnostics[0]?.code === "invalid-options",
      );
      await assert.rejects(
        () =>
          runPreviewFn(
            doc,
            Object.defineProperty({}, "referenceDate", {
              value: "bad",
            }) as never,
          ),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === "resolve.referenceDate" &&
          error.diagnostics[0]?.code === "invalid-options",
      );
      await assert.rejects(
        () =>
          runPreviewFn(
            doc,
            Object.create({ capabilities: ["unknown"] }) as never,
          ),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === "build.capabilities[0]" &&
          error.diagnostics[0]?.code === "missing-capability",
      );
    }
  });

  it("exposes and validates node entry option schemas without loading preview on import", async () => {
    assert.equal(exportNameSchema.safeParse("default").success, true);
    assert.equal(exportNameSchema.safeParse("").success, false);
    assert.equal(
      nodeResolveOptionsSchema.safeParse({
        fonts: [bundledFonts],
        useSystemFonts: true,
      }).success,
      true,
    );
    assert.equal(
      nodeResolveOptionsSchema.safeParse({ exportName: "DeckA" }).success,
      false,
    );
    assert.equal(
      nodeBuildOptionsSchema.safeParse({
        embedFonts: "subset",
        fonts: [systemFonts],
        useSystemFonts: false,
      }).success,
      true,
    );
    assert.equal(
      nodeBuildOptionsSchema.safeParse({ exportName: "DeckA" }).success,
      false,
    );
    assert.equal(
      buildFromSourceOptionsSchema.safeParse({
        exportName: "DeckA",
        embedFonts: "full",
        target: targets.baselineOnly,
        useSystemFonts: true,
        fonts: [bundledFonts],
      }).success,
      true,
    );
    assert.equal(
      buildFromSourceOptionsSchema.safeParse({ exportName: "" }).success,
      false,
    );
    assert.equal(
      previewFromSourceOptionsSchema.safeParse({
        exportName: "DeckA",
        pages: [1, 2],
      }).success,
      true,
    );
    assert.equal(
      previewFromSourceOptionsSchema.safeParse({ pages: [0] }).success,
      false,
    );
    assert.equal(
      nodePreviewOptionsSchema.safeParse({
        pages: [1, 2],
        fonts: [bundledFonts],
        useSystemFonts: true,
        capabilities: ["shape"],
      }).success,
      true,
    );
    assert.equal(
      nodePreviewOptionsSchema.safeParse({ exportName: "DeckA" }).success,
      false,
    );
    assert.equal(
      nodePreviewOptionsSchema.safeParse({ pages: [0] }).success,
      false,
    );
    assert.equal(
      resolveFromSourceOptionsSchema.safeParse({ exportName: "DeckA" }).success,
      true,
    );
    assert.equal(
      resolveFromSourceOptionsSchema.safeParse({ exportName: "" }).success,
      false,
    );

    const doc = deck({ width: 320, height: 180 }).append(slide({ id: "s1" }));
    await assert.rejects(
      () => nodeResolve(doc, { useSystemFonts: "yes" } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (d) =>
            d.code === "invalid-options" &&
            d.field === "useSystemFonts" &&
            d.expected === "boolean",
        ),
    );
    await assert.rejects(
      () => nodeBuild(doc, { fonts: "bad" } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (d) => d.code === "invalid-options" && d.field === "fonts",
        ),
    );
    await assert.rejects(
      () =>
        buildFromSource("/non-existent/deck.ts", {
          exportName: "",
        }),
      (error: unknown) => error instanceof BuildError,
    );
    await assert.rejects(
      () =>
        previewFromSource("/non-existent/deck.ts", {
          exportName: "",
        }),
      TypeError,
    );
    await assert.rejects(
      () =>
        previewFromSource("/non-existent/deck.ts", {
          pages: [0],
        }),
      RangeError,
    );
    await assert.rejects(
      () =>
        previewPng(doc, {
          useSystemFonts: "yes",
        } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (d) =>
            d.code === "invalid-options" &&
            d.field === "useSystemFonts" &&
            d.expected === "boolean",
        ),
    );
    await assert.rejects(
      () =>
        previewPng(doc, {
          pages: [0],
        }),
      RangeError,
    );

    const inheritedExtra = Object.create({ extra: 1 }) as never;
    const inheritedExportName = Object.create({ exportName: "x" }) as never;
    const inheritedBadSignal = Object.create({ signal: "bad" }) as never;
    for (const [label, invoke] of [
      ["nodeResolve", (opts: never) => nodeResolve(doc, opts)],
      ["nodeBuild", (opts: never) => nodeBuild(doc, opts)],
      ["previewPng", (opts: never) => previewPng(doc, opts)],
    ] as const) {
      for (const badUnknown of [
        { exportName: "x" } as never,
        inheritedExportName,
        { capabilities: ["shape"], exportName: "x" } as never,
      ]) {
        await assert.rejects(
          () => invoke(badUnknown),
          (error: unknown) =>
            error instanceof BuildError &&
            error.diagnostics[0]?.code === "unknown-prop" &&
            error.diagnostics[0]?.prop === "exportName",
          `${label} must throw BuildError(unknown-prop) for exportName`,
        );
      }
      await assert.rejects(
        () => invoke(inheritedExtra),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.code === "unknown-prop" &&
          error.diagnostics[0]?.prop === "extra",
        `${label} must throw BuildError(unknown-prop) for inherited extra key`,
      );
      for (const invalidVal of [
        null as never,
        [] as never,
        { signal: "bad" } as never,
        inheritedBadSignal,
      ]) {
        await assert.rejects(
          () => invoke(invalidVal),
          (error: unknown) =>
            error instanceof BuildError &&
            error.diagnostics[0]?.code === "invalid-options",
          `${label} must throw BuildError(invalid-options)`,
        );
      }
    }

    await assert.rejects(
      () => nodeBuild(doc, Object.create({ embedFonts: "partial" }) as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "target-violation" &&
        error.diagnostics[0]?.path === "build.embedFonts",
    );
    await assert.rejects(
      () =>
        buildFromSource(
          "/non-existent/deck.ts",
          Object.create({ extra: 1 }) as never,
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop" &&
        error.diagnostics[0]?.prop === "extra",
    );
    await assert.rejects(
      () =>
        previewFromSource(
          "/non-existent/deck.ts",
          Object.create({ extra: 1 }) as never,
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop" &&
        error.diagnostics[0]?.prop === "extra",
    );
  });
});

it("selects print header and footer independently of the notes capability", async () => {
  const document = deck({
    notesHeaderFooter: { header: "Presenter copy" },
    handoutHeaderFooter: { header: "Attendee copy" },
  }).append(slide({ id: "page" }));
  await assert.rejects(
    () => build(document, { capabilities: ["notes"] }),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics[0]?.code === "missing-capability",
  );
  const emitted = await build(document, {
    capabilities: ["footer-placeholder"],
  });
  const onlyPrint = createImporter(
    await selectCapabilities(["footer-placeholder"]),
  );
  const result = await onlyPrint(emitted.pptx);
  assert.deepEqual(
    structuredClone(result.document.props["notesHeaderFooter"]),
    { header: "Presenter copy" },
  );
  assert.deepEqual(
    structuredClone(result.document.props["handoutHeaderFooter"]),
    { header: "Attendee copy" },
  );

  const onlyNotes = createImporter(await selectCapabilities(["notes"]));
  const trimmed = await onlyNotes(emitted.pptx);
  assert.equal(trimmed.document.props["notesHeaderFooter"], undefined);
  assert.equal(trimmed.document.props["handoutHeaderFooter"], undefined);
  assert.equal(
    trimmed.report.diagnostics.filter(
      (item) =>
        item.code === "unsupported-mechanism" &&
        item.mechanismHint === "print-header-footer",
    ).length,
    2,
  );
});

it("rejects invalid referenceDate options uniformly across root, ./preview, and ./node entrypoints", async () => {
  const document = deck({ width: 320, height: 180 }).append(
    slide({ id: "date" }),
  );
  const checkDiagnostic = (error: unknown): boolean =>
    error instanceof BuildError &&
    error.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "invalid-options" &&
        diagnostic.field === "referenceDate",
    );

  for (const run of [resolve, build, preview]) {
    await assert.rejects(
      run(document, { referenceDate: "2026-02-30" }),
      checkDiagnostic,
    );
  }
  await assert.rejects(
    resolve(document, {
      capabilities: ["text"],
      referenceDate: "2026-02-30",
    }),
    checkDiagnostic,
  );
  await assert.rejects(
    build(document, {
      capabilities: ["text"],
      referenceDate: "2026-02-30",
    }),
    checkDiagnostic,
  );
  const dummyEntry = new URL("./stage-schemas.test.ts", import.meta.url);
  await assert.rejects(
    previewPng(document, { referenceDate: "2026-02-30" }),
    checkDiagnostic,
  );
  await assert.rejects(
    previewFromSource(dummyEntry, { referenceDate: "2026-02-30" }),
    checkDiagnostic,
  );
  await assert.rejects(
    resolveFromSource(dummyEntry, { referenceDate: "2026-02-30" }),
    checkDiagnostic,
  );
});
