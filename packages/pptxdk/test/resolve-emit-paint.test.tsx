import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";

import {
  emit,
  resolve,
  BuildError,
  CommonNode,
  PreviewPageRangeError as RootPreviewPageRangeError,
  createMorphScope,
  fade,
  font,
  formatBaseline,
  motionSchedule,
  preview as rootPreview,
  targets,
  transitions,
  type PreviewOptions,
  type PreviewPageResult,
  type PreviewResult,
} from "@officedk/pptxdk";
import { emit as emitFromBuild } from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
  type CapabilityModule,
} from "@officedk/pptxdk/capabilities";
import {
  paint,
  PreviewPageRangeError,
  preview,
} from "@officedk/pptxdk/preview";
import { Deck, Shape, Slide, Text } from "@officedk/pptxdk/react";
import {
  box,
  cell,
  row,
  table,
  chart,
  deck,
  image,
  section,
  shape,
  slide,
  text,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";
import { describe, it } from "vitest";

import { modifySfntTables } from "./acceptance/sfnt-test-helpers.ts";
import { encodePng } from "./helpers/png.ts";

const jostBookBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: jostBookBytes,
  },
]);

function withFontFsType(bytes: Uint8Array, fsType: number): Uint8Array {
  const copy = new Uint8Array(bytes);
  const view = new DataView(copy.buffer, copy.byteOffset, copy.byteLength);
  const tableCount = view.getUint16(4);
  for (let index = 0; index < tableCount; index += 1) {
    const record = 12 + index * 16;
    const tag = String.fromCharCode(...copy.subarray(record, record + 4));
    if (tag === "OS/2") {
      view.setUint16(view.getUint32(record + 8) + 8, fsType);
      return copy;
    }
  }
  throw new Error("Jost fixture must contain an OS/2 table");
}

describe("Seam 1 & Seam 3: public resolve / emit / paint & createResolver", () => {
  it("captures the editable document before the resolve Promise settles and uses that snapshot across emit and paint", async () => {
    const label = text("Before edit", {
      id: "headline",
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 220,
        height: 40,
        fontFamily: jostFont,
        fontSize: 16,
      },
    });
    const card = shape({
      id: "card",
      style: {
        position: "absolute",
        left: 20,
        top: 80,
        width: 120,
        height: 50,
        background: "#1D4ED8",
      },
    });
    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "s1", background: "#F8FAFC" }).append(label, card),
    );

    const pendingResolution = resolve(doc);
    label.content("After edit");
    card.style({ background: "#DC2626" });
    doc.append(slide({ id: "s2" }));

    assert(pendingResolution instanceof Promise);
    const firstResolution = await pendingResolution;
    assert.equal(
      firstResolution.slide("s1").get("headline").text,
      "Before edit",
    );

    const firstEmit = await emit(firstResolution);
    assert.deepEqual(Object.keys(firstEmit).toSorted(), ["pptx", "report"]);
    assert.equal("query" in firstEmit, false);
    const firstPaint = await paint(firstResolution);
    assert.equal(firstPaint.pages.length, 1);
    assert.ok(firstPaint.pages[0]?.svg?.includes('fill="#1D4ED8"'));
    assert.equal(firstPaint.pages[0]?.svg?.includes('fill="#DC2626"'), false);

    // Re-resolving reflects the updated document.
    const secondResolution = await resolve(doc);
    await emit(secondResolution);
    const secondPaint = await paint(secondResolution);
    assert.equal(secondPaint.pages.length, 2);
    assert.ok(secondPaint.pages[0]?.svg?.includes('fill="#DC2626"'));
  });

  it("scopes pages selection to paint and preview without omitting build slides or returning preview.build", async () => {
    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "p1", background: "#FFFFFF" }).append(
        shape({
          id: "s1",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 50,
            height: 40,
            background: "#111111",
          },
        }),
      ),
      slide({ id: "p2", background: "#FFFFFF" }).append(
        shape({
          id: "s2",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 50,
            height: 40,
            background: "#222222",
          },
        }),
      ),
    );

    const resolution = await resolve(doc);
    assert.equal((await paint(resolution)).pages.length, 2);
    assert.equal((await paint(resolution, { pages: [] })).pages.length, 0);
    assert.deepEqual(
      (await paint(resolution, { pages: [2] })).pages.map((page) => page.id),
      ["p2"],
    );

    for (const invalidPage of [0, -1, 1.5, 3]) {
      await assert.rejects(
        async () => paint(resolution, { pages: [invalidPage] }),
        RangeError,
      );
      await assert.rejects(
        () => preview(doc, { pages: [invalidPage] }),
        RangeError,
      );
    }

    const previewResult = await preview(doc, { pages: [2] });
    assert.deepEqual(Object.keys(previewResult).toSorted(), [
      "pages",
      "report",
      "slide",
      "slides",
    ]);
    assert.equal(previewResult.report.slides.length, 2);
    assert.equal(previewResult.slides.length, 2);
    assert.deepEqual(
      previewResult.pages.map((page) => page.id),
      ["p2"],
    );

    // Emit still writes the full deck regardless of paint page selection.
    await emit(resolution);
  });

  it("converges JSX expansion and imperative document authoring into matching resolution reports and painted canvases", async () => {
    const jsxTree = createElement(
      Deck,
      { width: 320, height: 180 },
      createElement(
        Slide,
        { id: "shared", background: "#F1F5F9" },
        createElement(Shape, {
          id: "card",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 120,
            height: 72,
            background: "#0F766E",
          },
        }),
        createElement(
          Text,
          {
            id: "label",
            style: {
              position: "absolute",
              left: 24,
              top: 112,
              width: 160,
              height: 32,
              fontFamily: jostFont,
              fontSize: 16,
            },
          },
          "Shared stage",
        ),
      ),
    );
    const imperativeDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "shared", background: "#F1F5F9" }).append(
        shape({
          id: "card",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 120,
            height: 72,
            background: "#0F766E",
          },
        }),
        text("Shared stage", {
          id: "label",
          style: {
            position: "absolute",
            left: 24,
            top: 112,
            width: 160,
            height: 32,
            fontFamily: jostFont,
            fontSize: 16,
          },
        }),
      ),
    );

    const jsxResolution = await resolve(jsxTree);
    const docResolution = await resolve(imperativeDoc);

    assert.deepEqual(jsxResolution.report, docResolution.report);
    const jsxPaint = await paint(jsxResolution);
    const docPaint = await paint(docResolution);
    assert.equal(jsxPaint.pages[0]?.svg, docPaint.pages[0]?.svg);
  });

  it("exports preview and PreviewPageRangeError from root with ./preview parity, 1-based page validation, and full-deck validation", async () => {
    assert.equal(RootPreviewPageRangeError, PreviewPageRangeError);
    assert.equal(typeof rootPreview, "function");

    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "p1", background: "#FFFFFF" }).append(
        shape({
          id: "box",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 60,
            height: 40,
            background: "#2563EB",
          },
        }),
      ),
      slide({ id: "p2", background: "#123456" }).append(
        shape({
          id: "box2",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 80,
            height: 40,
            background: "#FFFFFF",
          },
        }),
      ),
    );
    const options: PreviewOptions = { pages: [2] };
    const fromRoot: PreviewResult = await rootPreview(doc, options);
    const fromSubpath = await preview(doc, options);
    const rootPage: PreviewPageResult | undefined = fromRoot.pages[0];
    assert.equal(fromRoot.pages.length, 1);
    assert.equal(rootPage?.id, "p2");
    assert.equal(fromRoot.report.slides.length, 2);
    assert.equal(rootPage?.svg, fromSubpath.pages[0]?.svg);
    assert.ok(rootPage?.svg?.includes("<svg"));

    const noneSelected = await preview(doc, { pages: [] });
    assert.equal(noneSelected.pages.length, 0);
    assert.equal(noneSelected.report.slides.length, 2);

    for (const invalidPage of [0, -1, 1.5]) {
      await assert.rejects(
        () => preview(doc, { pages: [invalidPage] }),
        RangeError,
      );
      await assert.rejects(
        () =>
          preview(
            createElement(
              Deck,
              { width: 320, height: 180 },
              createElement(Slide, { id: "one" }),
            ),
            { pages: [invalidPage] },
          ),
        RangeError,
      );
    }

    await assert.rejects(
      () => rootPreview(doc, { pages: [1, 3] }),
      (error: unknown) =>
        error instanceof RangeError &&
        error instanceof RootPreviewPageRangeError &&
        error instanceof PreviewPageRangeError &&
        error.totalSlides === 2 &&
        error.requestedPages.length === 2 &&
        error.requestedPages[0] === 1 &&
        error.requestedPages[1] === 3,
    );

    const invalidUnselected = deck({ width: 320, height: 180 }).append(
      slide({ id: "broken-unselected" }).append(
        shape({
          id: "bad-x",
          style: {
            position: "absolute",
            left: Number.NaN,
            top: 0,
            width: 50,
            height: 50,
          },
        }),
      ),
      slide({ id: "valid-selected" }),
    );
    await assert.rejects(
      () => preview(invalidUnselected, { pages: [2] }),
      BuildError,
    );
  });

  it("resolves JSX directly through the root stage", async () => {
    const jsxElement = createElement(
      Deck,
      { width: 320, height: 180 },
      createElement(Slide, { id: "s1" }),
    );
    const pending = resolve(jsxElement);
    assert(pending instanceof Promise);
    assert.equal((await pending).report.slides[0]?.id, "s1");
  });

  it("assembles trimmed modules with createResolver, validates roots, and reports unsupported paint without blocking emit", async () => {
    const customNoPaintObject: CapabilityModule = {
      declaration: "custom-opaque",
      bind() {
        return {
          contract: {
            nativeKind: "sp",
            layoutStyle: {},
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            isContainer: false,
            hasExplicitSize: true,
          },
          resolve(context) {
            return {
              observation: {
                id: context.id,
                kind: "shape",
                name: "Opaque",
                box: { x: 10, y: 10, width: 60, height: 40 },
              },
              extensions: [],
              emit(emitContext) {
                return {
                  xml: `<p:sp><p:nvSpPr><p:cNvPr id="${emitContext.id}" name="Opaque"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="95250" y="95250"/><a:ext cx="571500" cy="381000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr></p:sp>`,
                };
              },
            };
          },
        };
      },
    };

    const customNoPaintBackground: CapabilityModule = {
      declaration: "custom-opaque-bg",
      containerSlots: { slide: ["background"] },
      slot: "background",
      bindSlide() {
        return {
          resolveSlide() {
            return {
              extensions: [],
              emit() {
                return {
                  xml: `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`,
                };
              },
            };
          },
        };
      },
    };

    const resolveCustom = createResolver([
      ...(await selectCapabilities(["shape"])),
      customNoPaintObject,
      customNoPaintBackground,
    ]);

    // Invalid root CommonNode throws BuildError ("invalid-structure").
    await assert.rejects(
      async () => resolveCustom(slide({ id: "not-a-deck" })),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "invalid-structure");
        return true;
      },
    );

    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "s1", background: "#112233" }).append(
        new CommonNode("opaque", "custom-opaque", { id: "op1" }),
      ),
      slide({ id: "s2" }).append(
        shape({
          id: "ok",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 60,
            height: 40,
            background: "#2563EB",
          },
        }),
      ),
    );

    const resolution = await resolveCustom(doc);
    await emitFromBuild(resolution);

    const painted = await paint(resolution);
    assert.equal(painted.pages[0]?.svg, undefined);
    assert.equal("png" in painted.pages[0]!, false);
    assert.deepEqual(
      painted.pages[0]?.errors.map((err) => ({
        code: err.code,
        capability:
          err.code === "preview-unsupported-capability"
            ? err.capability
            : undefined,
        message: err.message,
      })),
      [
        {
          code: "preview-unsupported-capability",
          capability: "custom-opaque",
          message: "Preview does not support custom-opaque",
        },
        {
          code: "preview-unsupported-capability",
          capability: "custom-opaque-bg",
          message: "Preview does not support custom-opaque-bg",
        },
      ],
    );
    assert.ok(painted.pages[1]?.svg?.includes("<svg"));
    assert.equal("png" in painted.pages[1]!, false);
    assert.deepEqual(painted.pages[1]?.errors, []);
    assert.deepEqual(painted.pages[1]?.placeholders, []);
  });

  it("splits ResolutionReport from BuildReport, rejects target on resolve, validates target on emit, and emits one Resolution to two targets", async () => {
    const doc = deck({
      title: "Multi-target Deck",
      width: 320,
      height: 180,
    }).append(
      slide({
        id: "s1",
        background: "#F8FAFC",
        transition: transitions.fade({ duration: 500 }),
      }).append(
        shape({
          id: "hero",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 100,
            height: 50,
            background: "#2563EB",
          },
          enter: fade(),
        }),
      ),
    );

    // Runtime callers passing target to resolve() must fail immediately with unknown-prop.
    await assert.rejects(
      async () => resolve(doc, { target: targets.baselineOnly } as never),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop",
    );

    const resolution = await resolve(doc);
    assert.equal(resolution.report.evidence, "generation");
    assert.equal(resolution.report.title, "Multi-target Deck");
    assert.deepEqual(resolution.report.extensions, ["p14"]);
    assert.equal("target" in resolution.report, false);

    // Invalid target shapes are rejected by emit().
    for (const invalidTarget of [
      null,
      { name: "", format: formatBaseline, extensions: [] },
      { name: "bad-ext", format: formatBaseline, extensions: ["p99"] },
      {
        name: "extra-key",
        format: formatBaseline,
        extensions: [],
        unexpected: true,
      },
    ]) {
      await assert.rejects(
        async () => emit(resolution, { target: invalidTarget as never }),
        BuildError,
      );
    }

    const p14OnlyTarget = {
      name: "p14-only",
      format: formatBaseline,
      extensions: ["p14"] as const,
    };
    const firstEmit = await emit(resolution, { target: p14OnlyTarget });
    const secondEmit = await emit(resolution, {
      target: targets.transitional,
    });

    assert.deepEqual(firstEmit.report.target, {
      name: "p14-only",
      format: formatBaseline,
      extensions: ["p14"],
    });
    assert.deepEqual(firstEmit.report.extensions, ["p14"]);
    assert.equal(firstEmit.report.title, "Multi-target Deck");
    assert.equal(firstEmit.report.slides, resolution.report.slides);
    assert.ok(motionSchedule(firstEmit.report.slides[0]!) !== undefined);

    assert.deepEqual(secondEmit.report.target, {
      name: targets.transitional.name,
      format: targets.transitional.format,
      extensions: ["p14", "p159", "c15"],
    });
    assert.deepEqual(secondEmit.report.extensions, ["p14"]);
    assert.equal(secondEmit.report.slides, resolution.report.slides);
    assert.ok(motionSchedule(secondEmit.report.slides[0]!) !== undefined);
  });

  it("allows resolve, paint, and preview to succeed when target forbids required mechanisms while emit throws forbidden-mechanism", async () => {
    const doc = deck({ width: 320, height: 180 }).append(
      section({ name: "Part 1" }).append(
        slide({ id: "intro", background: "#FFFFFF" }).append(
          shape({
            id: "box-1",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 80,
              height: 50,
              background: "#2563EB",
            },
          }),
        ),
        slide({
          id: "morph-slide",
          background: "#FFFFFF",
          transition: transitions.morph({
            duration: 800,
            fallback: transitions.fade(),
          }),
        }).append(
          text("Morph target", {
            id: "label-1",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 160,
              height: 40,
              fontFamily: jostFont,
              fontSize: 16,
            },
          }),
        ),
      ),
    );

    const resolution = await resolve(doc);
    assert.deepEqual(
      new Set(resolution.report.extensions),
      new Set(["p14", "p159"]),
    );
    assert.equal("target" in resolution.report, false);

    const painted = await paint(resolution);
    assert.equal(painted.pages.length, 2);
    for (const page of painted.pages) {
      assert.deepEqual(page.errors, []);
      assert.deepEqual(page.placeholders, []);
      assert.ok(typeof page.svg === "string" && page.svg.length > 0);
      assert.equal("png" in page, false);
    }

    const previewResult = await preview(doc);
    assert.deepEqual(
      new Set(previewResult.report.extensions),
      new Set(["p14", "p159"]),
    );
    assert.equal("target" in previewResult.report, false);
    assert.equal(previewResult.pages.length, 2);
    for (const page of previewResult.pages) {
      assert.deepEqual(page.errors, []);
      assert.deepEqual(page.placeholders, []);
      assert.ok(typeof page.svg === "string" && page.svg.includes("<svg"));
      assert.equal("png" in page, false);
    }

    await assert.rejects(
      async () => emit(resolution, { target: targets.baselineOnly }),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "target-violation"),
    );

    await emit(resolution, { target: targets.transitional });

    // c15 chart resolves cleanly and rejects targets omitting c15 during emit.
    const c15Doc = deck({ width: 480, height: 270 }).append(
      slide({ id: "c15-slide", background: "#FFFFFF" }).append(
        chart({
          id: "rings",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 320,
            height: 200,
          },
          groups: [
            {
              kind: "doughnut",
              data: { kind: "independent-categories" },
              series: [
                { name: "R1", categories: ["A", "B"], values: [10, 20] },
                { name: "R2", categories: ["B", "A"], values: [15, 25] },
              ],
              dataLabels: { value: true, category: true },
            },
          ],
        }),
      ),
    );
    const c15Resolution = await resolve(c15Doc);
    assert.deepEqual(c15Resolution.report.extensions, ["c15"]);
    await assert.rejects(
      async () => emit(c15Resolution, { target: targets.baselineOnly }),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "target-violation"),
    );
    await assert.rejects(
      async () =>
        emit(c15Resolution, {
          target: {
            name: "no-c15",
            format: formatBaseline,
            extensions: ["p14", "p159"],
          },
        }),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "target-violation"),
    );
    await emit(c15Resolution, {
      target: targets.transitional,
    });
  });

  it("rejects invalid documents directly during resolve without waiting for emit", async () => {
    // 1. Declaration parse error
    const invalidParseDoc = deck({ width: 320, height: 180 }).append(
      slide({
        id: "bad-transition",
        transition: transitions.fade({ duration: -1 }),
      }),
    );
    await assert.rejects(
      async () => resolve(invalidParseDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-prop",
    );

    // 2. Author ID conflict
    const duplicateIdDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "dup-slide" }).append(
        shape({
          id: "dup",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 40,
            height: 40,
          },
        }),
        shape({
          id: "dup",
          style: {
            position: "absolute",
            left: 60,
            top: 10,
            width: 40,
            height: 40,
          },
        }),
      ),
    );
    await assert.rejects(
      async () => resolve(duplicateIdDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "duplicate-id",
    );

    // 3. Morph continuity object kind mismatch (sp vs graphicFrame)
    const morph = createMorphScope();
    const hero = morph.handle("hero");
    const morphMismatchDoc = deck({ width: 480, height: 270 }).append(
      slide({ id: "m1" }).append(
        shape({
          id: "hero-shape",
          morphKey: hero,
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 80,
            height: 50,
          },
        }),
      ),
      slide({
        id: "m2",
        transition: transitions.morph({ fallback: transitions.fade() }),
      }).append(
        chart({
          id: "hero-chart",
          morphKey: hero,
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 200,
            height: 150,
          },
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "B"] },
              series: [{ name: "S1", values: [1, 2] }],
            },
          ],
        }),
      ),
    );
    await assert.rejects(
      async () => resolve(morphMismatchDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-continuity",
    );

    // 4. Layout error
    const invalidLayoutDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "bad-layout" }).append(
        box({
          id: "negative-padding",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 100,
            height: 80,
            display: "flex",
            padding: -10,
          },
        }),
      ),
    );
    await assert.rejects(
      async () => resolve(invalidLayoutDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-style",
    );
  });

  it("rejects embedFonts in resolve, allows resolve/paint/preview/unembedded emit with restricted font license, and fails only when emit embeds", async () => {
    const restrictedFont = font("Jost*", [
      { weight: 400, data: withFontFsType(jostBookBytes, 0x0002) },
    ]);
    const restrictedDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "restricted-slide", background: "#FFFFFF" }).append(
        text("Licensed text", {
          id: "licensed-text",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 240,
            height: 48,
            fontFamily: restrictedFont,
            fontSize: 18,
            color: "#0F172A",
          },
        }),
      ),
    );

    // Passing embedFonts to resolve() must fail immediately with unknown-prop.
    for (const mode of ["full", "subset"] as const) {
      await assert.rejects(
        async () => resolve(restrictedDoc, { embedFonts: mode } as never),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.code === "unknown-prop",
      );
    }

    // Resolve, paint, preview, and unembedded emit all succeed.
    const resolution = await resolve(restrictedDoc);
    const painted = await paint(resolution);
    assert.equal(painted.pages.length, 1);
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.deepEqual(painted.pages[0]?.placeholders, []);
    assert.ok(painted.pages[0]?.svg?.includes("<path"));
    assert.equal("png" in painted.pages[0], false);

    const previewed = await preview(restrictedDoc);
    assert.equal(previewed.pages.length, 1);
    assert.deepEqual(previewed.pages[0]?.errors, []);
    assert.deepEqual(previewed.pages[0]?.placeholders, []);
    assert.ok(previewed.pages[0]?.svg?.includes("<path"));
    assert.equal("png" in previewed.pages[0], false);

    await emit(resolution);

    // Requesting full or subset font embedding at emit() throws BuildError.
    for (const mode of ["full", "subset"] as const) {
      await assert.rejects(
        async () => emit(resolution, { embedFonts: mode }),
        (error: unknown) => {
          if (!(error instanceof BuildError)) return false;
          const diag = error.diagnostics[0];
          return (
            diag?.code === "font-unavailable" &&
            diag.reason === "license-restricted"
          );
        },
      );
    }

    // Subsetting-forbidden fsType (0x0100) still allows full embedding at emit, failing only on subset.
    const noSubsetFont = font("Jost*", [
      { weight: 400, data: withFontFsType(jostBookBytes, 0x0100) },
    ]);
    const noSubsetDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "no-subset-slide", background: "#FFFFFF" }).append(
        text("Full only", {
          id: "full-only-text",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 240,
            height: 48,
            fontFamily: noSubsetFont,
            fontSize: 18,
          },
        }),
      ),
    );
    const noSubsetResolution = await resolve(noSubsetDoc);
    await emit(noSubsetResolution, {
      embedFonts: "full",
    });
    await assert.rejects(
      async () => emit(noSubsetResolution, { embedFonts: "subset" }),
      (error: unknown) => {
        if (!(error instanceof BuildError)) return false;
        const diag = error.diagnostics[0];
        return (
          diag?.code === "font-unavailable" &&
          diag.reason === "subsetting-forbidden"
        );
      },
    );
  });
});

it("resolves mixed-script text and auto table cells from the same installed faces as explicit files", async () => {
  const bytes = readFileSync(
    new URL("./assets/fonts/ZCOOLXiaoWei_400Regular.ttf", import.meta.url),
  );
  for (const kind of ["text", "table"] as const) {
    let online = true;
    const resolve = createResolver(
      await selectCapabilities([kind === "table" ? "table" : "text"]),
    );
    const provider = async ({ family }: { readonly family: string }) => {
      assert(online);
      assert.equal(family, "ZCOOL XiaoWei");
      return [bytes];
    };
    const doc = (eastAsianFontFamily: string | ReturnType<typeof font>) => {
      const style = { fontFamily: jostFont, eastAsianFontFamily, fontSize: 18 };
      const mixed = "Latin 中文“字”";
      return deck({ width: 300, height: 140 }).append(
        slide({ id: "s" }).append(
          kind === "text"
            ? text(mixed, { id: "body", style: { ...style, width: 125 } })
            : table({ id: "body", columns: ["auto"] }).append(
                row().append(cell(mixed, { style })),
              ),
        ),
      );
    };
    const expected = await resolve(
      doc(font("ZCOOL XiaoWei", [{ data: bytes }])),
    );
    const actual = await resolve(doc("ZCOOL XiaoWei"), {
      fonts: [provider],
    });
    online = false;
    assert.deepEqual(actual.report.slides, expected.report.slides);
    for (const snapshot of [expected, actual])
      assert(snapshot.report.fonts.every((face) => face.hasResource));
    const actualPage = (await paint(actual)).pages[0]!;
    assert.deepEqual(actualPage.errors, []);
    assert.ok(actualPage.svg?.includes("<svg"));
    assert.equal(actualPage.svg, (await paint(expected)).pages[0]!.svg);
  }
});

describe("Preview SVG geometry and raster resource sanitization", () => {
  const png1x1 = new Uint8Array(
    Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4AWO4I+f2HwAFWgJAuOrDfQAAAABJRU5ErkJggg==",
      "base64",
    ),
  );

  it("reports rotated screen bounds and corners from painted real nodes", async () => {
    const doc = deck({ width: 320, height: 240 }).append(
      slide({ id: "geom" }).append(
        shape({
          id: "rot90",
          style: {
            position: "absolute",
            left: 100,
            top: 100,
            width: 80,
            height: 40,
            rotate: 90,
            background: "#2563EB",
          },
        }),
      ),
    );
    const painted = await paint(await resolve(doc));
    const node = painted.pages[0]?.nodes.find(
      (candidate) => candidate.authorId === "rot90",
    );
    assert.ok(node !== undefined);
    assert.deepEqual(node.bounds, { x: 120, y: 80, width: 40, height: 80 });
    assert.deepEqual(node.corners, [
      { x: 160, y: 80 },
      { x: 160, y: 160 },
      { x: 120, y: 160 },
      { x: 120, y: 80 },
    ]);
    assert.equal("png" in painted.pages[0]!, false);
  });

  it("hoists repeated image bytes into defs/use and drops offscreen resources without loading resvg", async () => {
    const offscreenPng = encodePng({
      width: 2,
      height: 2,
      data: new Uint8Array(16).fill(5),
    });
    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "images" }).append(
        image({
          id: "first",
          src: png1x1,
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 40,
            height: 30,
          },
        }),
        image({
          id: "offscreen",
          src: offscreenPng,
          style: {
            position: "absolute",
            left: 90_000,
            top: 10,
            width: 40,
            height: 30,
          },
        }),
        image({
          id: "second",
          src: new Uint8Array(png1x1),
          style: {
            position: "absolute",
            left: 60,
            top: 10,
            width: 80,
            height: 50,
          },
        }),
      ),
    );
    const painted = await paint(await resolve(doc));
    const svg = painted.pages[0]?.svg;
    assert.ok(svg !== undefined);
    assert.match(
      svg,
      /<defs><image id="[^"]+"[^>]*href="data:image\/png;base64,/u,
    );
    assert.match(svg, /<use href="#[^"]+"/u);
    assert.equal(
      svg.includes(Buffer.from(offscreenPng).toString("base64")),
      false,
    );

    const require = createRequire(import.meta.url);
    assert.equal(
      Object.keys(require.cache).some((id) => id.includes("resvg")),
      false,
      "Preview paint must not load @resvg/resvg-js",
    );
  });

  it("allows glyf TrueType fonts carrying EBDT/EBLC monochrome bitmap tables in paint and embedFonts while rejecting color and bitmap-only fonts", async () => {
    const ebdt = Uint8Array.of(0x00, 0x02, 0x00, 0x00);
    const eblc = Uint8Array.of(0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00);
    const cbdt = Uint8Array.of(0x00, 0x03, 0x00, 0x00);
    const cblc = Uint8Array.of(0x00, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00);
    const colr = Uint8Array.of(
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x0e,
      0x00,
      0x00,
      0x00,
      0x0e,
      0x00,
      0x00,
    );
    const cpal = Uint8Array.of(
      0x00,
      0x00,
      0x00,
      0x01,
      0x00,
      0x01,
      0x00,
      0x01,
      0x00,
      0x00,
      0x00,
      0x0e,
      0x00,
      0x00,
      0x00,
      0x00,
      0xff,
      0xff,
    );

    const makeTextDeck = (faceBytes: Uint8Array) => {
      const f = font("Jost*", [{ weight: 400, data: faceBytes }]);
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1", background: "#FFFFFF" }).append(
          text("Hello 123", {
            id: "t1",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 240,
              height: 40,
              fontFamily: f,
              fontSize: 20,
              color: "#111827",
            },
          }),
        ),
      );
    };

    // 1. Standard TrueType outline font with embedded EBDT/EBLC monochrome bitmap strikes (e.g. Windows Calibri).
    const hybridOutlineBitmapTtf = modifySfntTables(jostBookBytes, {
      set: { EBDT: ebdt, EBLC: eblc },
    });
    const hybridRes = await resolve(makeTextDeck(hybridOutlineBitmapTtf));
    const hybridPaint = await paint(hybridRes);
    assert.deepEqual(hybridPaint.pages[0]?.errors, []);
    assert.ok(hybridPaint.pages[0]?.svg?.includes("<path "));
    const fullEmit = await emit(hybridRes, { embedFonts: "full" });
    assert.ok(fullEmit.pptx.byteLength > 0);
    const subsetEmit = await emit(hybridRes, { embedFonts: "subset" });
    assert.ok(subsetEmit.pptx.byteLength > 0);

    // 2. Color fonts (COLR+CPAL and CBDT+CBLC) must still be rejected in paint and embedFonts.
    for (const colorTables of [
      { COLR: colr, CPAL: cpal },
      { CBDT: cbdt, CBLC: cblc },
    ] as const) {
      const colorTtf = modifySfntTables(jostBookBytes, { set: colorTables });
      const colorRes = await resolve(makeTextDeck(colorTtf));
      const colorPaint = await paint(colorRes);
      assert.ok(
        colorPaint.pages[0]?.errors.some(
          (e) =>
            e.code === "preview-unsupported-font" &&
            e.reason === "color-or-bitmap-font",
        ),
      );
      await assert.rejects(
        async () => emit(colorRes, { embedFonts: "full" }),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (d) =>
              d.code === "font-unavailable" &&
              d.reason === "unsupported-format",
          ),
      );
    }

    // 3. Pure monochrome bitmap font (EBDT/EBLC with no glyf/CFF vector outlines) must still be rejected.
    const pureBitmapTtf = modifySfntTables(jostBookBytes, {
      set: { EBDT: ebdt, EBLC: eblc },
      remove: ["glyf", "loca"],
    });
    const pureBitmapRes = await resolve(makeTextDeck(pureBitmapTtf));
    const pureBitmapPaint = await paint(pureBitmapRes);
    assert.ok(
      pureBitmapPaint.pages[0]?.errors.some(
        (e) =>
          e.code === "preview-unsupported-font" &&
          e.reason === "color-or-bitmap-font",
      ),
    );
    await assert.rejects(
      async () => emit(pureBitmapRes, { embedFonts: "full" }),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (d) =>
            d.code === "font-unavailable" && d.reason === "unsupported-format",
        ),
    );
  });

  it("paints high-resolution (>26 MP) valid JPEGs without hitting the default 512 MB decoder limit while still rejecting corrupt images", async () => {
    const buildSolidBaselineJpeg = (
      width: number,
      height: number,
    ): Uint8Array => {
      const blocksX = Math.ceil(width / 8);
      const blocksY = Math.ceil(height / 8);
      const scanBytes = Math.ceil((blocksX * blocksY * 3 * 2) / 8);
      const qTable = new Uint8Array(64).fill(1);
      const dhtSingleZero = [1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
      const segments: Uint8Array[] = [
        Uint8Array.of(0xff, 0xd8),
        Uint8Array.of(0xff, 0xdb, 0x00, 67, 0x00, ...qTable),
        Uint8Array.of(
          0xff,
          0xc0,
          0x00,
          17,
          8,
          (height >> 8) & 0xff,
          height & 0xff,
          (width >> 8) & 0xff,
          width & 0xff,
          3,
          1,
          0x11,
          0,
          2,
          0x11,
          0,
          3,
          0x11,
          0,
        ),
        Uint8Array.of(
          0xff,
          0xc4,
          0x00,
          3 + dhtSingleZero.length,
          0x00,
          ...dhtSingleZero,
        ),
        Uint8Array.of(
          0xff,
          0xc4,
          0x00,
          3 + dhtSingleZero.length,
          0x10,
          ...dhtSingleZero,
        ),
        Uint8Array.of(
          0xff,
          0xda,
          0x00,
          12,
          3,
          1,
          0x00,
          2,
          0x00,
          3,
          0x00,
          0,
          63,
          0,
        ),
        new Uint8Array(scanBytes),
        Uint8Array.of(0xff, 0xd9),
      ];
      const total = segments.reduce((sum, seg) => sum + seg.length, 0);
      const out = new Uint8Array(total);
      let offset = 0;
      for (const seg of segments) {
        out.set(seg, offset);
        offset += seg.length;
      }
      return out;
    };

    const largeJpeg = buildSolidBaselineJpeg(6400, 4400);
    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "large-photo" }).append(
        image({
          id: "photo",
          src: largeJpeg,
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 300,
            height: 160,
          },
        }),
      ),
    );
    const painted = await paint(await resolve(doc));
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.ok(
      painted.pages[0]?.svg?.includes("data:image/png;base64,"),
      "Expected high-resolution JPEG to paint as an embedded PNG data URL",
    );

    // Corrupt JPEG payload with valid header markers (passes resolve dimension sniffing)
    // but an invalid entropy stream must still report preview-corrupt-image during paint.
    const smallJpeg = buildSolidBaselineJpeg(32, 32);
    const corruptJpeg = new Uint8Array(smallJpeg);
    // Replace entropy-coded scan bytes before EOI (FF D9) with an illegal unstuffed marker.
    corruptJpeg[corruptJpeg.length - 6] = 0xff;
    corruptJpeg[corruptJpeg.length - 5] = 0xfe;
    const corruptDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "bad-photo" }).append(
        image({
          id: "bad",
          src: corruptJpeg,
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 100,
            height: 80,
          },
        }),
      ),
    );
    const corruptPainted = await paint(await resolve(corruptDoc));
    assert.ok(
      corruptPainted.pages[0]?.errors.some(
        (err) => err.code === "preview-corrupt-image",
      ),
    );
  });
});
