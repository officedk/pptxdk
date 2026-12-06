import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { preset, resolve } from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import {
  BuildError,
  CapabilityError,
  CommonNode,
  type CapabilityModule,
  type LayoutStyle,
} from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import { paintPng } from "@officedk/pptxdk/node";
import { box, deck, shape, slide, text } from "@officedk/pptxdk/vanilla";
import { createElement, type ReactNode } from "react";
import { describe, expect, it } from "vitest";

import { decodePng } from "../../../../helpers/png.ts";
import {
  runCapabilityScenario,
  type StageCounters,
} from "../../../acceptance-runner.ts";
import { paint } from "../../../adapters.ts";
import { Deck, Slide, expandDocument } from "../../../adapters.ts";
import {
  customBezierShape,
  shapeAndGroupRoundtripScenario,
} from "./mechanisms.ts";
import {
  shapePositiveScenario,
  shapePresetCatalogScenario,
  shapeRejectionScenario,
  shapeShadedFillsAndPathsScenario,
  shapeTextParityScenario,
} from "./scenarios.ts";

type CustomMarkerProps = {
  readonly id?: string;
  readonly x: number;
  readonly y: number;
  readonly size: number;
  readonly color: string;
};

function createMarkerNode(
  props: CustomMarkerProps,
): CommonNode<"marker", CustomMarkerProps> {
  return new CommonNode("marker", "custom-marker", props);
}

type ObjectModule = Extract<CapabilityModule, { readonly bind: unknown }>;
type SlideModule = Extract<CapabilityModule, { readonly bindSlide: unknown }>;

const customStyleKeys = new Set(["position", "left", "top", "width", "height"]);

/** Minimal public-author style guard mirroring the shape host contract for custom test modules. */
function parseCustomStyle(
  input: { readonly props: Readonly<Record<string, unknown>> },
  path: string,
): LayoutStyle {
  const style = input.props["style"];
  if (style === undefined) return {};
  if (typeof style !== "object" || style === null || Array.isArray(style)) {
    throw new CapabilityError(
      "invalid-style",
      "style must be an object",
      path,
      {
        field: "style",
      },
    );
  }
  const unknown = Object.keys(style).find((key) => !customStyleKeys.has(key));
  if (unknown !== undefined) {
    throw new CapabilityError(
      "unknown-style",
      `style contains unsupported property ${unknown}`,
      path,
      { prop: unknown, field: `style.${unknown}`, scope: "style" },
    );
  }
  return style;
}

const pxToEmu = (value: number): number => Math.round(value * 9525);
const xmlEscape = (value: string): string =>
  value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");

function previewDocWith(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (document: CommonNode) => {
    const resolution = await resolveWith(document);
    return {
      resolution,
      ...(await paint(resolution)),
    };
  };
}

function previewJsxWith(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (element: ReactNode) => {
    const resolution = await resolveWith(await expandDocument(element));
    return {
      resolution,
      ...(await paint(resolution)),
    };
  };
}

describe("Shape capability acceptance & bound extension contracts", () => {
  it("runs Shape dual-author positive and rejection scenarios through shared runner", async () => {
    const outDir = await mkdtemp(join(tmpdir(), "rp-shape-accept-"));
    try {
      for (const scenario of [
        shapePositiveScenario,
        shapePresetCatalogScenario,
        shapeTextParityScenario,
        shapeShadedFillsAndPathsScenario,
        shapeRejectionScenario,
      ]) {
        const { runs } = await runCapabilityScenario(scenario, {
          outputDir: outDir,
        });
        assert.equal(runs.length, 2);
        assert.deepEqual(
          runs.map((r) => r.author),
          ["jsx", "document"],
        );
      }
    } finally {
      await rm(outDir, { recursive: true, force: true });
    }
  }, 15_000);

  it("supports registering custom bound extension modules and missing preview rejection", async () => {
    const calls: string[] = [];

    const customMarkerWithPreview: ObjectModule = {
      declaration: "custom-marker",
      bind(input, parseContext) {
        const x = Number(input.props["x"]);
        const y = Number(input.props["y"]);
        const size = Number(input.props["size"]);
        const color = String(input.props["color"]) as `#${string}`;
        const contract = {
          nativeKind: "sp" as const,
          layoutStyle: parseCustomStyle(
            {
              props: {
                style: {
                  position: "absolute",
                  left: x,
                  top: y,
                  width: size,
                  height: size,
                },
              },
            },
            parseContext.path,
          ),
        };
        calls.push(`bind:${parseContext.path}`);

        return {
          contract,
          resolve(resolveContext) {
            calls.push(`resolve:${resolveContext.path}`);
            const box = resolveContext.layoutBox ?? {
              x,
              y,
              width: size,
              height: size,
            };
            const name = xmlEscape(`Marker ${resolveContext.id}`);
            return {
              observation: {
                id: resolveContext.id,
                kind: "shape",
                name,
                geometry: "ellipse",
                box,
              },
              extensions: [],
              emit(emitContext) {
                const xml = `<p:sp><p:nvSpPr><p:cNvPr id="${emitContext.id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${pxToEmu(box.x)}" y="${pxToEmu(box.y)}"/><a:ext cx="${pxToEmu(box.width)}" cy="${pxToEmu(box.height)}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/></p:spPr></p:sp>`;
                return { xml };
              },
              paint(paintContext) {
                calls.push(`paint:${paintContext.path}`);
                const resolved = paintContext.theme.resolveColor(color);
                return {
                  svg: `<circle cx="${box.x + box.width / 2}" cy="${box.y + box.height / 2}" r="${box.width / 2}" fill="#${resolved.hex}"/>`,
                };
              },
            };
          },
        };
      },
    };

    const customMarkerWithoutPreview: ObjectModule = {
      declaration: "custom-no-preview",
      bind(input, parseContext) {
        const contract = {
          nativeKind: "sp" as const,
          layoutStyle: parseCustomStyle(input, parseContext.path),
        };
        return {
          contract,
          resolve(resolveContext) {
            const box = resolveContext.layoutBox ?? {
              x: 0,
              y: 0,
              width: 20,
              height: 20,
            };
            return {
              observation: {
                id: resolveContext.id,
                kind: "shape",
                name: "NoPreview",
                geometry: "rect",
                box,
              },
              extensions: [],
              emit(emitContext) {
                return {
                  xml: `<p:sp><p:nvSpPr><p:cNvPr id="${emitContext.id}" name="NoPreview"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="190500" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr></p:sp>`,
                };
              },
            };
          },
        };
      },
    };

    const previewCustom = previewDocWith([
      ...(await selectCapabilities(["shape"])),
      customMarkerWithPreview,
      customMarkerWithoutPreview,
    ]);

    const doc = deck({ width: 200, height: 120 }).append(
      slide({ id: "valid-custom" }).append(
        createMarkerNode({
          id: "dot",
          x: 60,
          y: 20,
          size: 80,
          color: "#DC2626",
        }),
      ),
      slide({ id: "missing-preview-slide" }).append(
        new CommonNode("noprev", "custom-no-preview", {
          id: "opaque",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 20,
            height: 20,
          },
        }),
        createMarkerNode({
          id: "later-marker",
          x: 100,
          y: 20,
          size: 40,
          color: "#2563EB",
        }),
      ),
    );

    const result = await previewCustom(doc);
    // Page 1: renders cleanly with zero errors and draws the red circle.
    assert.deepEqual(result.pages[0]?.errors, []);
    assert.ok(result.pages[0]?.svg?.includes("<svg"));
    const pngResult = await paintPng(result.resolution);
    const pixels = decodePng(pngResult.pages[0]!.png!);
    const center = (60 * pixels.width + 100) * 4;
    assert.deepEqual(
      [...pixels.data.subarray(center, center + 4)],
      [0xdc, 0x26, 0x26, 255],
    );
    assert.equal(
      result.resolution.slide("valid-custom").get("dot").box?.width,
      80,
    );

    // Page 2: missing preview handler records PreviewError and omits SVG.
    assert.equal(result.pages[1]?.svg, undefined);
    expect(result.pages[1]?.errors).toEqual([
      {
        code: "preview-unsupported-capability",
        path: "deck/slide[missing-preview-slide]/custom-no-preview[opaque]",
        message: "Preview does not support custom-no-preview",
        capability: "custom-no-preview",
      },
    ]);

    // Same custom bound extension works via JSX expansion and shares trimmed constraints.
    const jsxCustomPreview = previewJsxWith([
      ...(await selectCapabilities(["shape"])),
    ]);
    const trimmedOk = await jsxCustomPreview(
      createElement(
        Deck,
        { width: 200, height: 120 },
        createElement(Slide, { id: "trimmed" }),
      ),
    );
    assert.ok(trimmedOk.pages[0]?.svg?.includes("<svg"));

    await assert.rejects(
      () =>
        jsxCustomPreview(
          createElement(
            Deck,
            { width: 200, height: 120 },
            createElement(Slide, { id: "missing-bg", background: "#123456" }),
          ),
        ),
      BuildError,
    );
    void shape;
    assert.ok(calls.some((entry) => entry.startsWith("bind:")));
    assert.ok(calls.some((entry) => entry.startsWith("resolve:")));
    assert.ok(calls.some((entry) => entry.startsWith("paint:")));
  });

  it("rejects non-bound capability modules at registration and invalid bound handles at bind time", async () => {
    const unboundObjectModule = {
      declaration: "unbound-object",
      parse() {
        return {
          contract: { nativeKind: "sp", layoutStyle: {} },
          parsed: {},
        };
      },
      resolve() {
        return {
          observation: { id: 2, kind: "shape", name: "Unbound" },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    } as unknown as CapabilityModule;

    const unboundSlideModule = {
      declaration: "unbound-slide",
      containerSlots: { slide: ["unboundSlide"] },
      slot: "timing",
      resolveSlide() {
        return { extensions: [], emit: () => ({ xml: "" }) };
      },
    } as unknown as CapabilityModule;

    for (const invalidModule of [unboundObjectModule, unboundSlideModule]) {
      assert.throws(
        () => createResolver([invalidModule]),
        (error: unknown) => {
          assert(error instanceof BuildError);
          assert.equal(error.diagnostics[0]?.code, "missing-capability");
          return true;
        },
      );
    }

    const brokenObjectBinding: ObjectModule = {
      declaration: "broken-object",
      bind() {
        return {
          contract: { nativeKind: "sp" },
        } as unknown as ReturnType<ObjectModule["bind"]>;
      },
    };
    const brokenObjectResolve = createResolver([brokenObjectBinding]);
    await assert.rejects(
      async () =>
        brokenObjectResolve(
          deck().append(
            slide({ id: "s1" }).append(
              new CommonNode("broken", "broken-object", { id: "bad-obj" }),
            ),
          ),
        ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "missing-capability");
        assert.equal(
          error.diagnostics[0]?.path,
          "deck/slide[s1]/broken-object[bad-obj]",
        );
        return true;
      },
    );

    const brokenSlideBinding: SlideModule = {
      declaration: "broken-slide",
      containerSlots: { slide: ["background"] },
      slot: "background",
      bindSlide() {
        return {} as unknown as ReturnType<SlideModule["bindSlide"]>;
      },
    };
    const brokenSlideResolve = createResolver([brokenSlideBinding]);
    await assert.rejects(
      async () =>
        brokenSlideResolve(
          deck().append(slide({ id: "s1", background: "#123456" })),
        ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "missing-capability");
        assert.equal(error.diagnostics[0]?.path, "deck/slide[s1]");
        return true;
      },
    );
  });

  it("executes shapeAndGroupRoundtripScenario with single pure-file roundtrip counters and isolated editable instances", async () => {
    const counters: StageCounters = {
      expandJsx: 0,
      buildDocument: 0,
      resolve: 0,
      emit: 0,
      paint: 0,
      import: 0,
      validate: 0,
    };
    const execution = await runCapabilityScenario(
      shapeAndGroupRoundtripScenario,
      { counters },
    );

    assert.deepEqual(counters, {
      expandJsx: 1,
      buildDocument: 1,
      resolve: 3,
      emit: 3,
      paint: 3,
      import: 1,
      validate: 3,
    });

    const findShape = (
      root: CommonNode,
      name: string,
    ): CommonNode | undefined => {
      if (root.type === "shape" && root.props["name"] === name) return root;
      for (const child of root.children) {
        if (child instanceof CommonNode) {
          const found = findShape(child, name);
          if (found !== undefined) return found;
        }
      }
      return undefined;
    };

    const expectedImportedGeometry = {
      type: "custom",
      width: 100,
      height: 100,
      paths: [{ commands: customBezierShape.paths[0]!.commands }],
    };

    const sharedCustom = findShape(
      execution.roundtrip.importedDocument,
      "Custom Radial",
    );
    assert.ok(sharedCustom !== undefined);
    assert.deepEqual(
      JSON.parse(JSON.stringify(sharedCustom.props["geometry"])),
      expectedImportedGeometry,
    );

    const editable = await execution.openEditableRoundtripDocument();
    const editableCustom = findShape(editable.document, "Custom Radial");
    assert.ok(editableCustom !== undefined);
    editableCustom.set({ name: "Edited Radial", geometry: "diamond" });

    const editedResolution = await resolve(editable.document);
    const editedObj = editedResolution.report.slides[0]?.objects.find(
      (object) => object.name === "Edited Radial",
    );
    assert.equal(editedObj?.geometry, "diamond");

    // Mutating the independent editable instance must not pollute the shared read-only roundtrip artifact.
    assert.equal(sharedCustom.props["name"], "Custom Radial");
    assert.deepEqual(
      JSON.parse(JSON.stringify(sharedCustom.props["geometry"])),
      expectedImportedGeometry,
    );
    assert.ok(
      execution.roundtrip.validation.slides[0]?.objects.some(
        (o) => o.name === "Custom Radial" && o.geometry === "custom",
      ),
    );
  });
});

it("rejects runtime preset adjustment guides and out-of-range values", async () => {
  const invalidGeometryCode = (error: unknown): boolean =>
    (error as { readonly code?: unknown }).code === "invalid-geometry";

  assert.throws(
    () => preset("hexagon" as never, { adj1: 15_000 } as never),
    invalidGeometryCode,
  );
  assert.throws(
    () => preset("pentagon" as never, { vf: 105_146 } as never),
    invalidGeometryCode,
  );
  for (const adj of [-2_147_483_649, 2_147_483_648, 0.5, Infinity, NaN]) {
    assert.throws(
      () => preset("hexagon" as never, { adj } as never),
      invalidGeometryCode,
    );
  }

  const invalidGeometries = [
    { type: "preset", name: "rect", adjust: { adj: 0 } },
    { type: "preset", name: "hexagon", adjust: { adj1: 15_000 } },
    { type: "preset", name: "star5", adjust: { hf: 105_146 } },
    { type: "preset", name: "rightArrow", adjust: { adj2: 2_147_483_648 } },
  ] as const;
  for (const geometry of invalidGeometries) {
    await assert.rejects(
      () =>
        resolve(
          deck().append(
            slide({ id: "adjustments" }).append(
              shape({
                geometry: geometry as never,
                style: { width: 100, height: 80 },
              }),
            ),
          ),
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          ({ code, field }) =>
            code === "invalid-geometry" &&
            field?.startsWith("geometry.adjust") === true,
        ),
    );
  }
});

it("reports font-unavailable instead of invalid-structure for a baseline Shape without font bytes", async () => {
  const document = deck({ width: 480, height: 270 }).append(
    slide({ id: "baseline-shape" }).append(
      box({
        style: {
          display: "flex",
          flexDirection: "row",
          alignItems: "baseline",
          width: 400,
          height: 100,
        },
      }).append(
        shape("Baseline Shape", {
          id: "b-shape",
          style: {
            width: 150,
            height: 40,
            verticalAlign: "top",
            fontFamily: "MissingBaselineShapeSans",
            fontSize: 16,
          },
        }),
      ),
    ),
  );
  await assert.rejects(
    () => resolve(document),
    (error: unknown) => {
      assert(error instanceof BuildError);
      const diagnostic = error.diagnostics[0];
      assert.equal(diagnostic?.code, "font-unavailable");
      if (diagnostic?.code === "font-unavailable") {
        assert.equal(diagnostic.reason, "missing-resource");
        assert.equal(diagnostic.font.family, "MissingBaselineShapeSans");
      }
      return true;
    },
  );
});

it("treats percent-width and absolute fixed-region Text and Shape as unmeasured text", async () => {
  const jostOnly = font(
    "Jost",
    [
      {
        weight: 400,
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Book.ttf",
            import.meta.url,
          ),
        ),
      },
    ],
    { substitute: true },
  );
  const document = deck({ width: 800, height: 500 }).append(
    slide({ id: "fixed-regions" }).append(
      shape("Percent width fixed height shape", {
        id: "pct-width-shape",
        style: {
          width: "50%",
          height: 60,
          fontFamily: "UnbundledFixedSans",
          fontSize: 18,
        },
      }),
      shape("Pinned top and bottom shape", {
        id: "abs-tb-shape",
        style: {
          position: "absolute",
          left: 40,
          right: 40,
          top: 120,
          bottom: 280,
          fontFamily: "UnbundledFixedSans",
          fontSize: 18,
        },
      }),
      text("Percent width fixed height text", {
        id: "pct-width-text",
        style: {
          width: "25%",
          height: 48,
          fontFamily: "UnbundledFixedSans",
          fontSize: 16,
        },
      }),
      text("中文固定区域", {
        id: "abs-inset-text",
        style: {
          position: "absolute",
          inset: 50,
          fontFamily: jostOnly,
          fontSize: 16,
        },
      }),
    ),
  );
  const resolution = await resolve(document);
  const slideLocator = resolution.slide("fixed-regions");

  assert.deepEqual(slideLocator.get("pct-width-shape").box, {
    x: 0,
    y: 0,
    width: 400,
    height: 60,
  });
  assert.equal(
    slideLocator.get("pct-width-shape").textMetrics?.status,
    "unmeasured",
  );
  assert.deepEqual(slideLocator.get("abs-tb-shape").box, {
    x: 40,
    y: 120,
    width: 720,
    height: 100,
  });
  assert.equal(
    slideLocator.get("abs-tb-shape").textMetrics?.status,
    "unmeasured",
  );
  assert.deepEqual(slideLocator.get("pct-width-text").box, {
    x: 0,
    y: 60,
    width: 200,
    height: 48,
  });
  assert.equal(
    slideLocator.get("pct-width-text").textMetrics?.status,
    "unmeasured",
  );
  assert.deepEqual(slideLocator.get("abs-inset-text").box, {
    x: 50,
    y: 50,
    width: 700,
    height: 400,
  });
  const insetMetrics = slideLocator.get("abs-inset-text").textMetrics;
  assert.equal(insetMetrics?.status, "unmeasured");
  if (insetMetrics?.status === "unmeasured") {
    assert.equal(insetMetrics.reason, "missing-glyphs");
  }
});
