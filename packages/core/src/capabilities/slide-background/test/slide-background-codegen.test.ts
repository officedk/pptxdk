import assert from "node:assert/strict";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { crc32, deflateSync } from "node:zlib";

import { describe, it } from "vitest";

import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  deck,
  defineSlideLayout,
  image,
  linearGradient,
  radialGradient,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "#/document/document.ts";
import {
  darker,
  defineTheme,
  lighter,
  resourceSourceSchema,
} from "#/kernel/index.ts";

function pngChunk(type: string, data: Uint8Array): Buffer {
  const typeBytes = Buffer.from(type, "ascii");
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.byteLength, 0);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([typeBytes, data])) >>> 0, 0);
  return Buffer.concat([length, typeBytes, data, crc]);
}

function createSolidPng(r: number, g: number, b: number): Uint8Array {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(4, 0);
  ihdr.writeUInt32BE(4, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const scanlines = Buffer.alloc(4 * (1 + 4 * 4));
  for (let y = 0; y < 4; y += 1) {
    const rowOffset = y * 17;
    scanlines[rowOffset] = 0;
    for (let x = 0; x < 4; x += 1) {
      const px = rowOffset + 1 + x * 4;
      scanlines[px] = r;
      scanlines[px + 1] = g;
      scanlines[px + 2] = b;
      scanlines[px + 3] = 255;
    }
  }
  return new Uint8Array(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      pngChunk("IHDR", ihdr),
      pngChunk("IDAT", deflateSync(scanlines)),
      pngChunk("IEND", new Uint8Array(0)),
    ]),
  );
}

describe("slide-background capability codegen", () => {
  it("generates image backgrounds and Image sources from the same linked resource", () => {
    const bgPng = createSolidPng(0x1e, 0x3a, 0x8a);
    const linkedImage = resourceSourceSchema.parse({
      externalUrl: "https://example.com/background.png",
    });
    const tempDir = mkdtempSync(join(tmpdir(), "pptxdk-bg-codegen-"));
    try {
      const bgFilePath = join(tempDir, "bg.png");
      writeFileSync(bgFilePath, bgPng);

      const brandTheme = defineTheme({
        name: "Brand",
        colors: { accent1: "#2563EB", accent2: "#7C3AED" },
      });

      const gradLayout = defineSlideLayout({
        id: "grad-layout",
        name: "Gradient Layout",
        type: "blank",
        background: radialGradient(
          { color: "#FEF3C7", position: 0 },
          { color: darker("accent2", 0.25), position: 1 },
        ),
      });

      const doc = deck({ width: 960, height: 540, theme: brandTheme }).append(
        slideMaster({
          id: "master-1",
          theme: brandTheme,
          background: lighter("accent1", 0.4),
        }).append(slideLayout(gradLayout)),
        slide({
          id: "s-linear",
          layout: gradLayout,
          background: linearGradient(
            90,
            { color: lighter("accent1", 0.3), position: 0 },
            { color: { color: "#38BDF8", alpha: 0.85 }, position: 1 },
          ),
        }).append(
          text("Gradient card", {
            id: "grad-text",
            style: {
              position: "absolute",
              left: 40,
              top: 40,
              width: 320,
              height: 80,
              background: linearGradient(45, "#0F172A", "#1D4ED8"),
            },
          }),
        ),
        slide({
          id: "s-ref",
          layout: gradLayout,
          background: { ref: 1001, color: "bg1" },
        }),
        slide({
          id: "s-img-bytes",
          layout: gradLayout,
          background: { image: bgPng },
        }),
        slide({
          id: "s-img-url",
          layout: gradLayout,
          background: { image: pathToFileURL(bgFilePath) },
        }),
        slide({
          id: "s-img-linked",
          layout: gradLayout,
          background: {
            image: linkedImage,
            fit: "contain",
            position: "center",
            opacity: 0.75,
          },
        }).append(image({ src: linkedImage })),
      );

      const generate = createCodegen(documentCapabilities);
      for (const target of ["vanilla", "react"] as const) {
        const res = generate(doc, { target });
        const source = res.files[res.entry] as string;
        const assetKeys = Object.keys(res.files).filter((k) =>
          k.startsWith("assets/"),
        );
        // bgPng and bgFilePath share identical bytes -> deduplicated into 1 asset.
        assert.equal(assetKeys.length, 1, `${target} image background asset`);
        const assetKey = assetKeys[0]!;
        assert.deepEqual(res.files[assetKey], bgPng);
        assert.ok(
          source.includes(`new URL("./${assetKey}", import.meta.url)`),
          `${target} asset URL`,
        );

        assert.match(source, /lighter\("accent1", 0\.4\)/u);
        assert.match(source, /darker\("accent2", 0\.25\)/u);
        assert.match(source, /lighter\("accent1", 0\.3\)/u);
        assert.match(source, /linearGradient\(/u);
        assert.match(source, /radialGradient\(/u);
        assert.match(source, /ref:\s*1001/u);
        assert.match(source, /image:\s*imageAsset/u);
        assert.equal(
          source.match(
            /externalUrl: "https:\/\/example\.com\/background\.png"/gu,
          )?.length,
          2,
        );
        assert.match(
          source,
          /fit: "contain",\s+position: "center",\s+opacity: 0\.75/u,
        );
      }
    } finally {
      rmSync(tempDir, { recursive: true, force: true });
    }
  });

  it("reports CodegenError with slide/layout background path on invalid or unreadable background declarations", () => {
    const generate = createCodegen(documentCapabilities);

    const missingBgDoc = deck({ width: 960, height: 540 }).append(
      slide({
        id: "s-missing-bg",
        background: { image: "/nonexistent/pptxdk-missing-bg.png" },
      }),
    );
    assert.throws(
      () => generate(missingBgDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s-missing-bg]@background",
    );

    const corruptBgDoc = deck({ width: 960, height: 540 }).append(
      slide({
        id: "s-corrupt-bg",
        background: { image: new Uint8Array([9, 8, 7]) },
      }),
    );
    assert.throws(
      () => generate(corruptBgDoc, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s-corrupt-bg]@background",
    );

    const badShapeBgDoc = deck({ width: 960, height: 540 }).append(
      slide({
        id: "s-invalid-bg",
        background: { unknownField: true } as never,
      }),
    );
    assert.throws(
      () => generate(badShapeBgDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s-invalid-bg]@background",
    );
  });
});
