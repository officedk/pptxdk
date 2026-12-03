import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { build } from "@officedk/pptxdk";
import { officialCapabilityNames } from "@officedk/pptxdk/capabilities";
import { Deck, Slide, Text } from "@officedk/pptxdk/react";
import { createElement } from "react";
import { describe, it } from "vitest";

const packageRoot = fileURLToPath(new URL("../", import.meta.url));
const png1x1Base64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4AWO4I+f2HwAFWgJAuOrDfQAAAABJRU5ErkJggg==";
const jpeg1x1Base64 =
  "/9j/4AAQSkZJRgABAQAAAQABAAD/2wCEAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRQBAwQEBQQFCQUFCRQNCw0UFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFP/AABEIAAEAAQMBEQACEQEDEQH/xAGiAAABBQEBAQEBAQAAAAAAAAAAAQIDBAUGBwgJCgsQAAIBAwMCBAMFBQQEAAABfQECAwAEEQUSITFBBhNRYQcicRQygZGhCCNCscEVUtHwJDNicoIJChYXGBkaJSYnKCkqNDU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6g4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2drh4uPk5ebn6Onq8fLz9PX29/j5+gEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoLEQACAQIEBAMEBwUEBAABAncAAQIDEQQFITEGEkFRB2FxEyIygQgUQpGhscEJIzNS8BVictEKFiQ04SXxFxgZGiYnKCkqNTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqCg4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2dri4+Tl5ufo6ery8/T19vf4+fr/2gAMAwEAAhEDEQA/AOMr+qz+cj//2Q==";

function runIsolated(conditions: readonly string[], script: string): string {
  const child = spawnSync(
    process.execPath,
    [...conditions, "--input-type=module", "--eval", script],
    { cwd: packageRoot, encoding: "utf8" },
  );
  assert.equal(child.status, 0, child.stderr || child.stdout);
  return child.stdout;
}

describe("@officedk/pptxdk centralized on-demand module isolation", () => {
  it("loads only the root consumer's selected implementations", () => {
    for (const conditions of [["--conditions=source"], []]) {
      for (const scenario of ["import", "empty", "text"]) {
        const child = spawnSync(
          process.execPath,
          [...conditions, "scripts/consumer/root-isolation.ts", scenario],
          {
            cwd: packageRoot,
            encoding: "utf8",
            env: { ...process.env, NODE_OPTIONS: "" },
          },
        );
        assert.equal(child.status, 0, child.stderr || child.stdout);
      }
    }
  });
  for (const capability of officialCapabilityNames) {
    it(`loads only ${capability} through the source and dist capability entrypoints`, () => {
      for (const conditions of [["--conditions=source"], []] as const) {
        const child = spawnSync(
          process.execPath,
          [
            ...conditions,
            "scripts/consumer/capability-isolation.ts",
            capability,
          ],
          {
            cwd: packageRoot,
            encoding: "utf8",
            env: { ...process.env, NODE_OPTIONS: "" },
          },
        );
        assert.equal(child.status, 0, child.stderr || child.stdout);
      }
    });
  }

  it("runs vanilla build, resolve, emit, importPptx, codegen, and @pptxdk/core without loading React, preview, resvg, image decoders, validation, or cli-contract across source and dist", () => {
    const script = `
import assert from "node:assert/strict";
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    if (
      specifier === "react" ||
      specifier === "react-reconciler" ||
      specifier.startsWith("react/") ||
      specifier === "@pptxdk/react" ||
      specifier.startsWith("@pptxdk/react/") ||
      specifier.includes("@pptxdk/preview") ||
      specifier.includes("@resvg/resvg-js") ||
      specifier.includes("jpeg-js") ||
      specifier.includes("@pptxdk/validation") ||
      specifier.includes("cli-contract") ||
      specifier.endsWith("/preview.ts") ||
      specifier.endsWith("/preview.js") ||
      specifier === "./preview.ts" ||
      specifier === "./preview.js"
    ) {
      throw new Error("Non-React/non-preview path loaded forbidden module: " + specifier);
    }
    const resolved = nextResolve(specifier, context);
    assert.ok(
      !resolved.url.includes("/preview/src/") && !resolved.url.includes("/preview/dist/"),
      "Vanilla processing loaded the preview package: " + resolved.url,
    );
    return resolved;
  },
});

const root = await import("@officedk/pptxdk");
const vanilla = await import("@officedk/pptxdk/vanilla");
const extensions = await import("@officedk/pptxdk/capabilities");
await import("@officedk/pptxdk/node");
const coreHost = await import("@pptxdk/core/kernel");

for (const key of [
  "hostNodeCreator",
  "insertDeclarationChild",
  "removeDeclarationChild",
  "replaceDeclarationProps",
  "setDeclarationText",
  "validateAuthorIdScopes",
]) {
  assert.ok(key in coreHost, "@pptxdk/core/host missing " + key);
}

assert.equal(typeof root.preview, "function");
assert.equal(typeof root.PreviewPageRangeError, "function");
assert.equal(typeof root.codegen, "function");
assert.equal(typeof root.CodegenError, "function");
assert.equal(root.codegenTargetSchema.parse("vanilla"), "vanilla");
assert.equal(root.codegenRuntimeSchema.parse("web"), "web");
assert.equal(typeof extensions.createResolver, "function");
assert.equal(typeof root.emit, "function");

const png = new Uint8Array(Buffer.from("${png1x1Base64}", "base64"));
const jpeg = new Uint8Array(Buffer.from("${jpeg1x1Base64}", "base64"));
const doc = vanilla.deck({ width: 960, height: 540 }).append(
  vanilla.slide({ id: "s1", background: { image: png }, transition: root.transitions.fade() }).append(
    vanilla.box().style({ width: 320, height: 80 }).append(
      vanilla.text("No React", { id: "t1", style: { position: "absolute", left: 8, top: 8, width: 200, height: 32 } }),
    ),
    vanilla.shape("Shape", { id: "sh1", style: { position: "absolute", left: 8, top: 100, width: 80, height: 40, background: "#336699" } }),
    vanilla.image({ id: "img-png", src: png, fit: "cover", style: { position: "absolute", left: 100, top: 100, width: 40, height: 40 } }),
    vanilla.image({ id: "img-jpg", src: jpeg, style: { position: "absolute", left: 150, top: 100, width: 40, height: 40 } }),
    vanilla.group({ id: "g1" }).append(
      vanilla.shape({ id: "g-sh", style: { position: "absolute", left: 200, top: 100, width: 40, height: 40 } }),
    ),
    vanilla.table({ id: "tbl1", columns: [80, "1fr"], style: { position: "absolute", left: 8, top: 160, width: 200, fontSize: 12 } }).append(
      vanilla.row({ style: { height: 24 } }).append(vanilla.cell("A"), vanilla.cell("B")),
    ),
    vanilla.chart({
      id: "cht1",
      style: { position: "absolute", left: 240, top: 160, width: 200, height: 120 },
      groups: [{ kind: "column", data: { kind: "shared-categories", categories: ["Q1"] }, series: [{ name: "S", values: [1] }] }],
    }),
  ),
);

const resolution = await root.resolve(doc);
const emitted = await root.emit(resolution);
const built = await root.build(doc);
assert.ok(emitted.pptx.byteLength > 0 && built.pptx.byteLength > 0);
assert.equal(built.report.slides[0]?.objects.length, 7);

const imported = await root.importPptx(new Uint8Array(built.pptx));
assert.equal(imported.report.slideCount, 1);
const reEmitted = await root.emit(await root.resolve(imported.document));
assert.ok(reEmitted.pptx.byteLength > 0);
const generated = root.codegen(imported.document, { target: "vanilla" });
assert.equal(typeof generated.files[generated.entry], "string");

process.stdout.write("ok");
`;

    for (const conditions of [["--conditions=source"], []] as const) {
      assert.equal(runIsolated(conditions, script), "ok");
    }
  }, 45_000);

  it("lazily awaits the shared HarfBuzz WASM initialization and cancels only the requesting emit", () => {
    const script = `
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { emit, font, resolve } from "@officedk/pptxdk";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";

const bytes = await readFile(new URL("./test/assets/fonts/Jost-400-Book.ttf", import.meta.url));
const typeface = font("Jost*", [{ weight: 400, data: bytes }]);
const resolution = await resolve(deck({ width: 320, height: 180 }).append(slide({ id: "s1" }).append(
  text("Async subset", {
    style: { position: "absolute", left: 0, top: 0, width: 240, height: 40, fontFamily: typeface, fontSize: 18 },
  }),
)));
const started = Promise.withResolvers();
const ready = Promise.withResolvers();
const instantiate = WebAssembly.instantiate;
let initializations = 0;
WebAssembly.instantiate = async (...args) => {
  initializations += 1;
  started.resolve();
  await ready.promise;
  return instantiate(...args);
};

await emit(resolution, { embedFonts: "full" });
assert.equal(initializations, 0);

const controller = new AbortController();
const reason = new Error("cancelled while the subsetter initializes");
const cancelled = emit(resolution, { embedFonts: "subset", signal: controller.signal });
const rejected = assert.rejects(cancelled, (error) => error === reason);
const continuing = emit(resolution, { embedFonts: "subset" });
await Promise.race([
  started.promise,
  continuing.then(() => assert.fail("Subset emit finished without asynchronous WASM initialization")),
]);
try {
  controller.abort(reason);
  await rejected;
} finally {
  ready.resolve();
}
const result = await continuing;
assert.ok(result.pptx.byteLength > 0);
assert.equal(initializations, 1);
process.stdout.write("ok");
`;

    for (const conditions of [["--conditions=source"], []] as const) {
      assert.equal(runIsolated(conditions, script), "ok");
    }
  }, 45_000);

  it("defers React loading until JSX build and never loads preview, rasterizer, decoders, or validation during JSX build across source and dist", () => {
    const script = `
import assert from "node:assert/strict";
import { registerHooks } from "node:module";

const loaded = new Set();
registerHooks({
  resolve(specifier, context, nextResolve) {
    if (
      specifier.includes("@pptxdk/preview") ||
      specifier.includes("@resvg/resvg-js") ||
      specifier.includes("jpeg-js") ||
      specifier.includes("@pptxdk/validation")
    ) {
      throw new Error("JSX build loaded forbidden dependency: " + specifier);
    }
    const resolved = nextResolve(specifier, context);
    if (specifier === "react" || specifier === "react-reconciler") {
      loaded.add(specifier);
    }
    if (specifier === "@pptxdk/react" || resolved.url.endsWith("/react/dist/index.js")) {
      loaded.add("@pptxdk/react");
    }
    return resolved;
  },
});

const { build } = await import("@officedk/pptxdk");
assert.equal(loaded.size, 0, "Importing @officedk/pptxdk eagerly loaded: " + [...loaded].join(", "));

const { createElement } = await import("react");
const { Deck, Image, Shape, Slide } = await import("@officedk/pptxdk/react");
const pngBytes = new Uint8Array(Buffer.from("${png1x1Base64}", "base64"));
const jpegBytes = new Uint8Array(Buffer.from("${jpeg1x1Base64}", "base64"));

const result = await build(
  createElement(
    Deck,
    { width: 320, height: 180 },
    createElement(
      Slide,
      { id: "jsx-s1" },
      createElement(Shape, { id: "jsx-sh1", style: { position: "absolute", left: 10, top: 10, width: 40, height: 40 } }, "JSX"),
      createElement(Image, { style: { position: "absolute", left: 60, top: 10, width: 40, height: 40 }, src: pngBytes, fit: "cover" }),
      createElement(Image, { style: { position: "absolute", left: 110, top: 10, width: 40, height: 40 }, src: jpegBytes }),
    ),
  ),
);
assert.ok(result.pptx instanceof Uint8Array && result.pptx.byteLength > 0);
assert.ok(loaded.has("@pptxdk/react") && loaded.has("react") && loaded.has("react-reconciler"));
process.stdout.write("ok");
`;

    for (const conditions of [["--conditions=source"], []] as const) {
      assert.equal(runIsolated(conditions, script), "ok");
    }
  }, 45_000);

  it("isolates preview entrypoints: plain document, JSX, and @pptxdk/preview paint avoid resvg; zero-page/error paintPng avoids resvg; non-preview ./node APIs avoid resvg; renderable PNG preview loads resvg on demand", () => {
    const plainPreviewScript = `
import assert from "node:assert/strict";
import { registerHooks } from "node:module";

const rasterDecoders = new Set();
registerHooks({
  resolve(specifier, context, nextResolve) {
    if (
      specifier === "react" ||
      specifier === "react-reconciler" ||
      specifier.startsWith("react/") ||
      specifier === "@pptxdk/react" ||
      specifier.startsWith("@pptxdk/react/") ||
      specifier.includes("@resvg/resvg-js") ||
      specifier.includes("@pptxdk/validation")
    ) {
      throw new Error("Plain preview loaded React, resvg, or validation: " + specifier);
    }
    if (specifier === "jpeg-js") {
      assert.ok(
        context.parentURL?.includes("/preview/src/") || context.parentURL?.includes("/preview/dist/"),
        "Raster decoder must be loaded by the preview package: " + context.parentURL,
      );
      rasterDecoders.add(specifier);
    }
    return nextResolve(specifier, context);
  },
});

const { deck, image, slide, shape } = await import("@officedk/pptxdk/vanilla");
const { preview: rootPreview } = await import("@officedk/pptxdk");
const { preview } = await import("@officedk/pptxdk/preview");
assert.equal(rasterDecoders.size, 0);
const sampleDoc = deck({ width: 320, height: 180 }).append(
  slide({ id: "s1", background: "#112233" }).append(
    shape({ style: { position: "absolute", left: 10, top: 10, width: 40, height: 40, background: "#FF0000" } }),
    image({ src: new Uint8Array(Buffer.from("${png1x1Base64}", "base64")), style: { position: "absolute", left: 60, top: 10, width: 40, height: 40 } }),
    image({ src: new Uint8Array(Buffer.from("${jpeg1x1Base64}", "base64")), style: { position: "absolute", left: 110, top: 10, width: 40, height: 40 } }),
  ),
);
const result = await preview(sampleDoc);
assert.deepEqual(result.pages[0]?.errors, []);
assert.equal("png" in result.pages[0], false);
assert.ok(result.pages[0]?.svg?.includes("<svg") && result.pages[0].svg.includes("data:image/png;base64,"));
assert.deepEqual(rasterDecoders, new Set(["jpeg-js"]));

const rootResult = await rootPreview(sampleDoc);
assert.deepEqual(rootResult.pages[0]?.errors, []);
assert.equal("png" in rootResult.pages[0], false);
assert.equal(rootResult.pages[0]?.svg, result.pages[0]?.svg);

const { paint } = await import("@pptxdk/preview");
const { createResolver } = await import("@pptxdk/core/kernel");
const { createDeckNode, createSlideNode } = await import("@pptxdk/core/kernel");
const { shapeCapability, createShapeNode } = await import("@pptxdk/core/capabilities/shape");
const d = createDeckNode({ width: 320, height: 180 });
const s = createSlideNode({ id: "s1" });
s.append(createShapeNode({ id: "box", style: { position: "absolute", left: 10, top: 10, width: 40, height: 40, background: "#2563EB" } }));
d.append(s);
const painted = await paint(await createResolver([shapeCapability])({ children: [d] }));
assert.equal("png" in painted.pages[0], false);
assert.ok(painted.pages[0]?.svg?.includes('fill="#2563EB"'));
process.stdout.write("ok");
`;

    const nodeNonRenderableScript = `
import assert from "node:assert/strict";
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { registerHooks } from "node:module";
import { tmpdir } from "node:os";
import { join } from "node:path";

registerHooks({
  resolve(specifier, context, nextResolve) {
    if (specifier.includes("@resvg/resvg-js")) {
      throw new Error("forbidden @resvg/resvg-js load: " + specifier);
    }
    return nextResolve(specifier, context);
  },
});

const previewEntry = await import("@officedk/pptxdk/preview");
const nodeEntry = await import("@officedk/pptxdk/node");
const { deck, slide, text } = await import("@officedk/pptxdk/vanilla");

assert.equal(previewEntry.previewPageNumberSchema.safeParse(2).success, true);
const doc = deck({ width: 320, height: 180 }).append(
  slide({ id: "s1" }).append(
    text("Unbundled", {
      id: "t1",
      style: { position: "absolute", left: 10, top: 10, width: 120, height: 32, fontFamily: "NoSuchFont" },
    }),
  ),
);

const resolved = await nodeEntry.resolve(doc);
const built = await nodeEntry.build(doc);
assert.ok(built.pptx.byteLength > 0);

const zeroPages = await previewEntry.paint(resolved, { pages: [] });
assert.equal(zeroPages.pages.length, 0);
const zeroPngPages = await nodeEntry.paintPng(resolved, { pages: [] });
assert.equal(zeroPngPages.pages.length, 0);

// All-error pages must omit svg and png without importing @resvg/resvg-js.
const allErrorPng = await nodeEntry.paintPng(resolved);
assert.equal(allErrorPng.pages.length, 1);
assert.equal(allErrorPng.pages[0]?.errors[0]?.code, "preview-missing-font");
assert.equal(allErrorPng.pages[0]?.svg, undefined);
assert.equal(allErrorPng.pages[0]?.png, undefined);

const tempDir = mkdtempSync(join(tmpdir(), "pptxdk-rt04-iso-"));
try {
  mkdirSync(join(tempDir, "node_modules", "@officedk"), { recursive: true });
  symlinkSync(process.cwd(), join(tempDir, "node_modules", "@officedk", "pptxdk"), "dir");
  const sourcePath = join(tempDir, "deck.mjs");
  const pptxPath = join(tempDir, "deck.pptx");
  writeFileSync(
    sourcePath,
    'import { deck, slide, text } from "@officedk/pptxdk/vanilla"; export default deck().append(slide({ id: "s1" }).append(text("Node source", { style: { width: 180 } })));',
    "utf8",
  );
  writeFileSync(pptxPath, built.pptx);
  await nodeEntry.resolveFromSource(sourcePath);
  await nodeEntry.buildFromSource(sourcePath);
  await nodeEntry.importPptxFile(pptxPath);
} finally {
  rmSync(tempDir, { recursive: true, force: true });
}
process.stdout.write("ok");
`;

    const nodeOnDemandPngScript = (
      mode: "paintPng" | "previewPng" | "previewFromSource",
    ) => `
import assert from "node:assert/strict";
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { registerHooks } from "node:module";
import { tmpdir } from "node:os";
import { join } from "node:path";

let resvgLoads = 0;
registerHooks({
  resolve(specifier, context, nextResolve) {
    if (specifier.includes("@resvg/resvg-js")) {
      resvgLoads += 1;
    }
    return nextResolve(specifier, context);
  },
});

const nodeEntry = await import("@officedk/pptxdk/node");
const { deck, shape, slide } = await import("@officedk/pptxdk/vanilla");
assert.equal(resvgLoads, 0, "Importing @officedk/pptxdk/node must not eagerly load @resvg/resvg-js");

const doc = deck({ width: 320, height: 180 }).append(
  slide({ id: "s1" }).append(
    shape({ id: "box", style: { position: "absolute", left: 10, top: 10, width: 60, height: 40, background: "#2563EB" } }),
  ),
);

let result;
if (${JSON.stringify(mode)} === "paintPng") {
  const resolution = await nodeEntry.resolve(doc);
  assert.equal(resvgLoads, 0);
  result = await nodeEntry.paintPng(resolution);
} else if (${JSON.stringify(mode)} === "previewPng") {
  result = await nodeEntry.previewPng(doc);
} else {
  const tempDir = mkdtempSync(join(tmpdir(), "pptxdk-rt04-src-png-"));
  try {
    mkdirSync(join(tempDir, "node_modules", "@officedk"), { recursive: true });
    symlinkSync(process.cwd(), join(tempDir, "node_modules", "@officedk", "pptxdk"), "dir");
    const entry = join(tempDir, "deck.mjs");
    writeFileSync(
      entry,
      'import { deck, shape, slide } from "@officedk/pptxdk/vanilla"; export default deck({ width: 320, height: 180 }).append(slide({ id: "s1" }).append(shape({ style: { position: "absolute", left: 10, top: 10, width: 60, height: 40, background: "#2563EB" } })));',
      "utf8",
    );
    result = await nodeEntry.previewFromSource(entry);
  } finally {
    rmSync(tempDir, { recursive: true, force: true });
  }
}

assert.ok(resvgLoads > 0, "Expected renderable PNG preview to load @resvg/resvg-js on demand");
assert.deepEqual(result.pages[0]?.errors, []);
assert.ok(result.pages[0]?.svg?.includes("<svg"));
assert.ok(result.pages[0]?.png instanceof Uint8Array && result.pages[0].png.byteLength > 0);
process.stdout.write("ok");
`;

    const jsxPreviewClosureScript = `
import assert from "node:assert/strict";
import { registerHooks } from "node:module";
import { createElement } from "react";

registerHooks({
  resolve(specifier, context, nextResolve) {
    if (
      specifier.includes("@resvg/resvg-js") ||
      specifier.includes("@pptxdk/validation") ||
      specifier === "vitest" ||
      specifier.includes("/core/test/")
    ) {
      throw new Error("Production preview loaded forbidden dependency: " + specifier);
    }
    return nextResolve(specifier, context);
  },
});

const { Deck, Slide, Shape } = await import("@officedk/pptxdk/react");
const { preview } = await import("@officedk/pptxdk/preview");
const result = await preview(
  createElement(
    Deck,
    { width: 320, height: 180 },
    createElement(
      Slide,
      { id: "s1" },
      createElement(Shape, { style: { position: "absolute", left: 10, top: 10, width: 40, height: 40, background: "#2563EB" } }),
    ),
  ),
);
assert.equal("png" in result.pages[0], false);
assert.ok(result.pages[0]?.svg?.includes('fill="#2563EB"'));
process.stdout.write("ok");
`;

    for (const conditions of [["--conditions=source"], []] as const) {
      assert.equal(runIsolated(conditions, plainPreviewScript), "ok");
      assert.equal(runIsolated(conditions, nodeNonRenderableScript), "ok");
      assert.equal(runIsolated(conditions, jsxPreviewClosureScript), "ok");
      for (const mode of [
        "paintPng",
        "previewPng",
        "previewFromSource",
      ] as const) {
        assert.equal(
          runIsolated(conditions, nodeOnDemandPngScript(mode)),
          "ok",
        );
      }
    }
  }, 45_000);

  it("isolates trimmed capability selection (selectCapabilities) and standalone table+chart paint without loading unselected capabilities", async () => {
    const sample = await build(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "trimmed" },
          createElement(
            Text,
            {
              id: "t1",
              name: "Label",
              style: {
                position: "absolute",
                left: 16,
                top: 16,
                width: 200,
                height: 40,
              },
            },
            "Selective Import",
          ),
        ),
      ),
    );
    const sampleBase64 = Buffer.from(sample.pptx).toString("base64");
    const jostReadPath = "./test/assets/fonts/Jost-400-Book.ttf";
    assert.ok(
      readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url))
        .byteLength > 0,
    );

    const trimmedVanillaScript = `
import { readFileSync } from "node:fs";
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    const resolved = nextResolve(specifier, context);
    if (
      resolved.url.endsWith("/core/src/capabilities/text/text.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/text/text.js") ||
      resolved.url.endsWith("/core/src/capabilities/chart/chart.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/chart/chart.js") ||
      resolved.url.endsWith("/core/src/capabilities/table/table.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/table/table.js")
    ) {
      throw new Error("unselected capability implementation loaded: " + resolved.url);
    }
    if (
      specifier === "react" ||
      specifier === "react-reconciler" ||
      specifier.startsWith("react/") ||
      specifier === "@pptxdk/react" ||
      specifier.startsWith("@pptxdk/react/") ||
      specifier.includes("@pptxdk/preview") ||
      specifier.includes("@resvg/resvg-js")
    ) {
      throw new Error("vanilla trimmed build loaded forbidden dependency: " + specifier);
    }
    return resolved;
  },
});

const { createMorphScope, createMotionScopeHandle, deck, defineTheme, fade, font, linearGradient, motionScope, paragraph, preset, shape, slide, span, step, transitions } = await import("@officedk/pptxdk/vanilla");
const { build } = await import("@officedk/pptxdk");

const jostBytes = new Uint8Array(readFileSync(${JSON.stringify(jostReadPath)}));
const family = font("Jost", [{ weight: 400, data: jostBytes }], { substitute: true });
const theme = defineTheme({ name: "TrimmedVanilla", fonts: { major: family, minor: family } });
const morph = createMorphScope();
const hero = morph.handle("hero");
const scope = createMotionScopeHandle();
const doc = deck({ width: 240, height: 120, theme }).append(
  slide({ id: "trimmed-vanilla", transition: transitions.fade() }).append(
    step({ n: 1 }).append(
      motionScope(scope).append(
        shape({
          id: "plain",
          morphKey: hero,
          geometry: preset("roundRect", { adj: 20000 }),
          style: { position: "absolute", left: 0, top: 0, width: 20, height: 20, background: linearGradient(90, "#0F766E", "#14B8A6") },
          enter: fade({ duration: 150 }),
        }),
      ),
    ),
    shape("Shape text", { id: "labeled", name: "labeled", style: { position: "absolute", left: 24, top: 0, width: 100, height: 32 } }),
    shape({ id: "rich", name: "rich", style: { position: "absolute", left: 24, top: 40, width: 120, height: 32 } }).content(paragraph(span("Rich shape"))),
  ),
  slide({ id: "trimmed-vanilla-next", transition: transitions.morph({ fallback: transitions.fade() }) }).append(
    shape({ id: "plain-next", morphKey: hero, geometry: preset("roundRect", { adj: 20000 }), style: { position: "absolute", left: 20, top: 10, width: 40, height: 40, background: "#0F766E" } }),
  ),
);
const result = await build(doc, { capabilities: ["shape", "motion", "transition"] });
if (!(result.pptx instanceof Uint8Array) || result.pptx.byteLength === 0) throw new Error("Expected PPTX bytes");
const texts = result.report.slides[0]?.objects.map((o) => o.name);
process.stdout.write(JSON.stringify(texts));
`;

    const trimmedReactScript = `
import { readFileSync } from "node:fs";
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    const resolved = nextResolve(specifier, context);
    if (
      resolved.url.endsWith("/core/src/capabilities/text/text.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/text/text.js") ||
      resolved.url.endsWith("/core/src/capabilities/chart/chart.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/chart/chart.js") ||
      resolved.url.endsWith("/core/src/capabilities/table/table.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/table/table.js")
    ) {
      throw new Error("unselected capability implementation loaded: " + resolved.url);
    }
    if (specifier.includes("@pptxdk/preview") || specifier.includes("@resvg/resvg-js")) {
      throw new Error("react trimmed build loaded preview dependency: " + specifier);
    }
    return resolved;
  },
});

const { createElement } = await import("react");
const { createMorphScope, createMotionScopeHandle, Deck, defineTheme, fade, font, linearGradient, MotionScope, P, preset, Shape, Slide, Span, Step, transitions } = await import("@officedk/pptxdk/react");
const { build } = await import("@officedk/pptxdk");

const jostBytes = new Uint8Array(readFileSync(${JSON.stringify(jostReadPath)}));
const family = font("Jost", [{ weight: 400, data: jostBytes }], { substitute: true });
const theme = defineTheme({ name: "TrimmedReact", fonts: { major: family, minor: family } });
const morph = createMorphScope();
const hero = morph.handle("hero");
const scope = createMotionScopeHandle();
const tree = createElement(
  Deck,
  { width: 240, height: 120, theme },
  createElement(
    Slide,
    { id: "trimmed-react", transition: transitions.fade() },
    createElement(
      Step,
      { n: 1 },
      createElement(
        MotionScope,
        { scope },
        createElement(Shape, { id: "plain", morphKey: hero, geometry: preset("roundRect", { adj: 20000 }), style: { position: "absolute", left: 0, top: 0, width: 20, height: 20, background: linearGradient(90, "#0F766E", "#14B8A6") }, enter: fade({ duration: 150 }) }),
      ),
    ),
    createElement(Shape, { id: "labeled", name: "labeled", style: { position: "absolute", left: 24, top: 0, width: 100, height: 32 } }, "React shape text"),
    createElement(Shape, { id: "rich", name: "rich", style: { position: "absolute", left: 24, top: 40, width: 120, height: 32 } }, createElement(P, null, createElement(Span, null, "Rich react shape"))),
  ),
  createElement(
    Slide,
    { id: "trimmed-react-next", transition: transitions.morph({ fallback: transitions.fade() }) },
    createElement(Shape, { id: "plain-next", morphKey: hero, geometry: preset("roundRect", { adj: 20000 }), style: { position: "absolute", left: 20, top: 10, width: 40, height: 40, background: "#0F766E" } }),
  ),
);
const result = await build(tree, { capabilities: ["shape", "motion", "transition"] });
if (!(result.pptx instanceof Uint8Array) || result.pptx.byteLength === 0) throw new Error("Expected PPTX bytes");
const texts = result.report.slides[0]?.objects.map((o) => o.name);
process.stdout.write(JSON.stringify(texts));
`;

    const selectiveImportScript = `
import assert from "node:assert/strict";
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    const resolved = nextResolve(specifier, context);
    if (
      specifier === "@pptxdk/core" ||
      resolved.url.endsWith("/core/src/document/all.ts") ||
      resolved.url.endsWith("/core/dist/document/all.js") ||
      resolved.url.endsWith("/core/src/capabilities/chart/chart.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/chart/chart.js") ||
      specifier === "react" ||
      specifier === "@pptxdk/react" ||
      specifier.includes("@pptxdk/preview") ||
      specifier.includes("@resvg/resvg-js") ||
      specifier.includes("@pptxdk/validation")
    ) {
      throw new Error("selective createImporter loaded forbidden module: " + resolved.url);
    }
    return resolved;
  },
});

const { emit } = await import("@officedk/pptxdk");
const { createImporter, selectCapabilities, createResolver } = await import("@officedk/pptxdk/capabilities");
const modules = await selectCapabilities(["text"]);
const importer = createImporter(modules);
const bytes = new Uint8Array(Buffer.from("${sampleBase64}", "base64"));
const pendingImport = importer(bytes);
bytes.fill(0);
const imported = await pendingImport;
assert.equal(imported.report.slideCount, 1);
assert.deepEqual(imported.report.diagnostics, []);
const emitted = await emit(await createResolver(modules)(imported.document));
assert.ok(emitted.pptx instanceof Uint8Array && emitted.pptx.byteLength > 0);
process.stdout.write("ok");
`;

    const tableChartWithoutTextScript = `
import { readFileSync } from "node:fs";
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    if (
      specifier === "@pptxdk/core/capabilities/text" ||
      specifier.includes("@resvg/resvg-js") ||
      specifier.endsWith("/core/src/capabilities/text/text.ts") ||
      specifier.endsWith("/core/dist/capabilities/text/text.js")
    ) {
      throw new Error("Loaded forbidden module: " + specifier);
    }
    const resolved = nextResolve(specifier, context);
    if (
      resolved.url.endsWith("/core/src/capabilities/text/text.ts") ||
      resolved.url.endsWith("/core/dist/capabilities/text/text.js")
    ) {
      throw new Error("Loaded forbidden text capability module: " + resolved.url);
    }
    return resolved;
  },
});

const { createResolver } = await import("@pptxdk/core/kernel");
const { createDeckNode, createSlideNode } = await import("@pptxdk/core/kernel");
const { tableCapability, createTableNode, createRowNode, createCellNode } = await import("@pptxdk/core/capabilities/table");
const { chartCapability, createChartNode } = await import("@pptxdk/core/capabilities/chart");
const { font } = await import("@pptxdk/core/document");
const { emit } = await import("@pptxdk/core/stages");
const { paint } = await import("@pptxdk/preview");

const jost = font("Jost*", [{ weight: 400, data: new Uint8Array(readFileSync(${JSON.stringify(jostReadPath)})) }]);
const doc = createDeckNode({ width: 640, height: 360 });
const s1 = createSlideNode({ id: "table-and-chart" });
const tbl = createTableNode({ id: "tbl", columns: [120, 120], style: { position: "absolute", left: 20, top: 20, width: 240, fontFamily: jost, fontSize: 16, color: "#111827" } });
const row1 = createRowNode({ style: { height: 40 } });
row1.append(createCellNode({}).content("Alpha"), createCellNode({}).content("Beta"));
tbl.append(row1);
s1.append(
  tbl,
  createChartNode({
    id: "cht",
    title: "Sales",
    legend: "bottom",
    style: { position: "absolute", left: 280, top: 20, width: 320, height: 240, fontFamily: jost, fontSize: 14 },
    groups: [{ kind: "column", data: { kind: "shared-categories", categories: ["Q1", "Q2"] }, series: [{ name: "Actual", values: [12, 24] }] }],
  }),
);
doc.append(s1);
const resolution = await createResolver([tableCapability, chartCapability])({ children: [doc] });
if ((await emit(resolution)).pptx.byteLength === 0) throw new Error("Expected PPTX output");
const page = (await paint(resolution)).pages[0];
if (!page || page.errors.length > 0 || "png" in page || !page.svg?.includes("<path")) {
  throw new Error("Expected clean page paint without textCapability");
}
process.stdout.write("ok");
`;

    for (const conditions of [["--conditions=source"], []] as const) {
      assert.deepEqual(
        JSON.parse(runIsolated(conditions, trimmedVanillaScript)),
        ["!!hero", "labeled", "rich"],
      );
      assert.deepEqual(
        JSON.parse(runIsolated(conditions, trimmedReactScript)),
        ["!!hero", "labeled", "rich"],
      );
      assert.equal(runIsolated(conditions, selectiveImportScript), "ok");
    }
    assert.equal(
      runIsolated(["--conditions=source"], tableChartWithoutTextScript),
      "ok",
    );
  }, 45_000);
});
