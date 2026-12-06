import assert from "node:assert/strict";
import {
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import { BuildError, font, resolve, type FontProvider } from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  bundledFonts,
  nodePreviewOptionsSchema,
  paintPng,
  previewFromSource,
  previewPng,
  resolve as nodeResolve,
  resolveFromSource,
  systemFonts,
  type NodePreviewOptions,
  type PngPaintResult,
  type PngPreviewPageResult,
  type PngPreviewResult,
} from "@officedk/pptxdk/node";
import { preview } from "@officedk/pptxdk/preview";
import { deck, shape, slide, text } from "@officedk/pptxdk/vanilla";
import { renderAsync } from "@resvg/resvg-js";
import { describe, it } from "vitest";

import { decodePng } from "./helpers/png.ts";

const jostBook = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);

const missingFontDoc = () =>
  deck().append(
    slide({ id: "s1" }).append(
      text("Default Noto Sans SC text", {
        id: "t1",
        style: { width: 200 },
      }),
    ),
  );

describe("root zero-font boundary and @officedk/pptxdk/node font conveniences", () => {
  it("rasterizes a selected slide from its original SVG at the requested DPI", async () => {
    const document = deck().append(
      slide({ id: "first" }),
      slide({ id: "second" }).append(
        shape({
          style: {
            width: 23,
            height: 15,
            background: "#2563EB",
            borderRadius: 5,
          },
        }),
      ),
    );
    const resolution = await nodeResolve(document);
    const defaults = await paintPng(resolution);
    assert.deepEqual(
      defaults.pages.map(({ png }) => {
        const { width, height } = decodePng(png!);
        return [width, height];
      }),
      [
        [1280, 720],
        [1280, 720],
      ],
    );

    const selected = await paintPng(resolution, { pages: [2], dpi: 150 });
    assert.deepEqual(
      selected.pages.map(({ page }) => page),
      [2],
    );
    const [page] = selected.pages;
    assert.equal(page!.svg, defaults.pages[1]!.svg);
    const { width, height } = decodePng(page!.png!);
    assert.deepEqual([width, height], [2000, 1125]);
    const reference = await renderAsync(defaults.pages[1]!.svg!, {
      font: { loadSystemFonts: false },
      fitTo: { mode: "zoom", value: 1.5625 },
    });
    assert.deepEqual(page!.png, new Uint8Array(reference.asPng()));
    const previewed = await previewPng(document, { pages: [2], dpi: 150 });
    assert.deepEqual(previewed.pages, selected.pages);
  });

  it("rejects invalid DPI before loading a deck or painting pages", async () => {
    const document = deck().append(slide({ id: "first" }));
    const resolution = await nodeResolve(document);
    for (const dpi of [0, -150, Infinity, NaN, "150" as unknown as number]) {
      for (const run of [
        () => paintPng(resolution, { pages: [], dpi }),
        () => previewPng(document, { dpi }),
        () => previewFromSource("./missing.tsx", { dpi }),
      ]) {
        await assert.rejects(run, {
          name: "RangeError",
          message: "Preview DPI must be a positive finite number",
        });
      }
    }
  });

  it("keeps root entrypoints and createResolver free of default fonts and surfaces guidance in font-unavailable", async () => {
    const doc = missingFontDoc();
    const customResolve = createResolver(await selectCapabilities(["text"]));

    for (const run of [
      () => resolve(doc),
      () => preview(doc),
      () => customResolve(doc),
    ]) {
      await assert.rejects(
        run,
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (diagnostic) =>
              diagnostic.code === "font-unavailable" &&
              diagnostic.reason === "missing-resource" &&
              diagnostic.message.includes("options.fonts") &&
              diagnostic.message.includes("@officedk/pptxdk/node"),
          ),
      );
    }

    const withExplicitFont = await resolve(doc, {
      fonts: [bundledFonts],
    });
    assert.equal(
      withExplicitFont.slide("s1").get("t1").textMetrics?.status,
      "measured",
    );
  });

  it("mounts bundledFonts offline by default in @officedk/pptxdk/node and respects options.fonts priority", async () => {
    const doc = deck().append(
      slide({ id: "s1" }).append(
        text("Regular", {
          id: "regular",
          style: { width: 200 },
        }),
        text("Bold", {
          id: "bold",
          style: { fontWeight: 700, width: 200 },
        }),
      ),
    );

    const resolved = await nodeResolve(doc);
    assert.equal(
      resolved.slide("s1").get("regular").textMetrics?.status,
      "measured",
    );
    assert.equal(
      resolved.slide("s1").get("bold").textMetrics?.status,
      "measured",
    );
    // bundledFonts serves weights 400/700 normal with canonical spacing and returns undefined otherwise.
    assert.ok(
      await bundledFonts({
        family: "  noto   sans  sc ",
        weight: 400,
        style: "normal",
      }),
    );
    assert.ok(
      await bundledFonts({
        family: "Noto Sans SC",
        weight: 700,
        style: "normal",
      }),
    );
    assert.equal(
      await bundledFonts({
        family: "Noto Sans SC",
        weight: 400,
        style: "italic",
      }),
      undefined,
    );
    assert.equal(
      await bundledFonts({
        family: "Other Font",
        weight: 400,
        style: "normal",
      }),
      undefined,
    );

    const controller = new AbortController();
    const cancelReason = new Error("caller aborted");
    controller.abort(cancelReason);
    await assert.rejects(
      async () =>
        bundledFonts(
          { family: "Noto Sans SC", weight: 400, style: "normal" },
          controller.signal,
        ),
      (error: unknown) => error === cancelReason,
    );

    // Caller options.fonts must precede bundledFonts and systemFonts.
    const calls: string[] = [];
    const overrideFont = font(
      "Noto Sans SC",
      [{ weight: 400, style: "normal", data: jostBook }],
      { substitute: true, embeddable: false },
    );
    const customDoc = deck().append(
      slide({ id: "s1" }).append(
        text("Custom First", {
          id: "t1",
          style: { fontFamily: "Noto Sans SC", fontWeight: 400, width: 200 },
        }),
        text("Jost Fallback", {
          id: "t2",
          style: { fontFamily: "Jost*", width: 200 },
        }),
      ),
    );
    const tailProvider: FontProvider = async (descriptor) => {
      calls.push(`tail:${descriptor.family}:${descriptor.weight}`);
      if (descriptor.family === "Jost*") {
        return jostBook;
      }
      return undefined;
    };
    const res = await nodeResolve(customDoc, {
      fonts: [overrideFont, tailProvider],
      useSystemFonts: false,
    });
    assert.equal(res.slide("s1").get("t1").textMetrics?.status, "measured");
    assert.equal(res.report.fonts[0]?.substitute, true);
    assert.equal(res.slide("s1").get("t2").textMetrics?.status, "measured");
    // Override took priority without querying bundledFonts or tail for Noto Sans SC 400.
    assert.deepEqual(calls, ["tail:Jost*:400"]);
  });

  it("shares Node font assembly across resolveFromSource and previewFromSource", async () => {
    const tempDir = mkdtempSync(join(tmpdir(), "pptxdk-rt03-node-src-"));
    try {
      mkdirSync(join(tempDir, "node_modules", "@officedk"), {
        recursive: true,
      });
      symlinkSync(
        fileURLToPath(new URL("../", import.meta.url)),
        join(tempDir, "node_modules", "@officedk", "pptxdk"),
        "dir",
      );
      const entry = join(tempDir, "deck.mjs");
      writeFileSync(
        entry,
        `import { deck, slide, text } from "@officedk/pptxdk/vanilla";
export default deck().append(
  slide({ id: "s1" }).append(
    text("Source Noto", { id: "t1", style: { width: 200 } }),
  ),
);
`,
        "utf8",
      );
      const r = await resolveFromSource(entry);
      assert.equal(r.slide("s1").get("t1").textMetrics?.status, "measured");
      const p = await previewFromSource(entry);
      assert.equal(p.pages.length, 1);

      // SystemFonts pre-aborted check ensures clean AbortSignal handling.
      const aborted = new AbortController();
      aborted.abort(new Error("aborted system query"));
      await assert.rejects(
        async () =>
          systemFonts(
            { family: "Arial", weight: 400, style: "normal" },
            aborted.signal,
          ),
        /aborted system query/,
      );
    } finally {
      rmSync(tempDir, { recursive: true, force: true });
    }
  });

  it("exposes paintPng, previewPng, and nodePreviewOptionsSchema with bundledFonts default, caller priority, snapshot isolation, and per-page signal cancellation", async () => {
    const validOptions: NodePreviewOptions = {
      fonts: [bundledFonts],
      useSystemFonts: false,
      pages: [1],
      capabilities: ["text", "shape"],
    };
    assert.equal(
      nodePreviewOptionsSchema.safeParse(validOptions).success,
      true,
    );
    assert.equal(
      nodePreviewOptionsSchema.safeParse({ useSystemFonts: "yes" }).success,
      false,
    );
    assert.equal(
      nodePreviewOptionsSchema.safeParse({ exportName: "default" }).success,
      false,
    );

    const mixedDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "missing-font" }).append(
        text("Missing font face", {
          id: "t-missing",
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 200,
            height: 40,
            fontFamily: "NoSuchFontFamily",
          },
        }),
      ),
      slide({ id: "healthy-noto" }).append(
        text("季度报告 Ready", {
          id: "t-ok",
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 240,
            fontSize: 20,
          },
        }),
        shape({
          id: "badge",
          style: {
            position: "absolute",
            left: 16,
            top: 100,
            width: 80,
            height: 40,
            background: "#1D4ED8",
          },
        }),
      ),
    );

    // Paint via paintPng from resolved document: error slide omits svg+png, healthy slide emits both.
    const resolved = await nodeResolve(mixedDoc);
    const painted: PngPaintResult = await paintPng(resolved);
    assert.equal(painted.pages.length, 2);
    const pages: readonly PngPreviewPageResult[] = painted.pages;
    const [errPage, okPage] = pages;
    assert.equal(errPage?.errors[0]?.code, "preview-missing-font");
    assert.equal(errPage?.svg, undefined);
    assert.equal(errPage?.png, undefined);
    assert.deepEqual(okPage?.errors, []);
    assert.ok(okPage?.svg?.includes("<svg"));
    assert.ok(okPage?.png instanceof Uint8Array);
    const decoded = decodePng(okPage.png);
    assert.deepEqual([decoded.width, decoded.height], [320, 180]);

    // previewPng defaults to bundledFonts, snapshots CommonNode before first await, and matches paintPng.
    const mutableDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "snap" }).append(
        text("Before mutation", {
          id: "label",
          style: { position: "absolute", left: 12, top: 12, width: 200 },
        }),
      ),
    );
    const pendingPreview: Promise<PngPreviewResult> = previewPng(mutableDoc);
    mutableDoc.append(slide({ id: "extra-after-call" }));
    const previewed = await pendingPreview;
    assert.equal(previewed.pages.length, 1);
    assert.equal(previewed.slide("snap").get("label").text, "Before mutation");
    assert.deepEqual(previewed.pages[0]?.errors, []);
    assert.ok(previewed.pages[0]?.svg?.includes("<svg"));
    assert.ok(previewed.pages[0]?.png instanceof Uint8Array);

    // Caller options.fonts precedes bundledFonts in previewPng.
    const overrideFont = font(
      "Noto Sans SC",
      [{ weight: 400, style: "normal", data: jostBook }],
      { substitute: true },
    );
    const overridden = await previewPng(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "ov" }).append(
          text("Override", {
            id: "ov-t",
            style: { position: "absolute", left: 10, top: 10, width: 160 },
          }),
        ),
      ),
      { fonts: [overrideFont] },
    );
    assert.equal(overridden.report.fonts[0]?.substitute, true);
    assert.ok(overridden.pages[0]?.png instanceof Uint8Array);

    // Pre-aborted signal rejects with the original reason across paintPng and previewPng.
    const preAborted = new AbortController();
    const abortReason = new Error("pre-aborted png preview");
    preAborted.abort(abortReason);
    await assert.rejects(
      () => paintPng(resolved, { signal: preAborted.signal }),
      (error: unknown) => error === abortReason,
    );
    await assert.rejects(
      () => previewPng(mutableDoc, { signal: preAborted.signal }),
      (error: unknown) => error === abortReason,
    );
  });
});
