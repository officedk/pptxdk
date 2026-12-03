import assert from "node:assert/strict";
import { crc32, deflateSync } from "node:zlib";

import { describe, it } from "vitest";

import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import { deck, image, preset, slide, text } from "#/document/document.ts";

function pngChunk(type: string, data: Uint8Array): Buffer {
  const typeBytes = Buffer.from(type, "ascii");
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.byteLength, 0);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([typeBytes, data])) >>> 0, 0);
  return Buffer.concat([length, typeBytes, data, crc]);
}

function createSamplePngBytes(): Uint8Array {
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
      scanlines[px] = 0x10;
      scanlines[px + 1] = 0x70;
      scanlines[px + 2] = 0xc0;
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

const sampleGifBytes = new Uint8Array(
  Buffer.from(
    "47494638396101000100800000ffffff0000002c00000000010001000002024401003b",
    "hex",
  ),
);

describe("image capability codegen", () => {
  it("extracts embedded images from Uint8Array bytes, deduplicates shared assets, and preserves crop/transforms/style", () => {
    const pngBytes = createSamplePngBytes();

    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(
        image({
          id: "hero-bytes",
          name: "Hero Image",
          alt: "Blue square",
          src: pngBytes,
          fit: "cover",
          crop: { left: 0.1, top: 0.2 },
          geometry: preset("roundRect", { adj: 20000 }),
          link: { url: "https://example.com" },
          style: {
            position: "absolute",
            left: 40,
            top: 50,
            width: 240,
            height: 160,
            flipH: true,
            rotate: 15,
            opacity: 0.85,
            border: {
              color: "#0F172A",
              width: 2,
              style: "dashed",
            },
          },
        }),
        image({
          id: "hero-dup",
          src: new Uint8Array(pngBytes),
          style: {
            position: "absolute",
            left: 320,
            top: 50,
            width: 120,
            height: 120,
          },
        }),
        image({
          id: "badge-gif",
          src: sampleGifBytes,
          style: {
            position: "absolute",
            left: 480,
            top: 50,
            width: 40,
            height: 40,
            flipV: true,
          },
        }),
      ),
    );

    const generate = createCodegen(documentCapabilities);

    for (const target of ["vanilla", "react"] as const) {
      const result = generate(doc, { target });
      const source = result.files[result.entry] as string;
      const assetPaths = Object.keys(result.files).filter((key) =>
        key.startsWith("assets/"),
      );
      // Both PNG buffers share the exact same SHA-256 -> deduplicated into 1 png + 1 gif.
      assert.equal(assetPaths.length, 2, `${target} asset count`);
      const pngAssetPath = assetPaths.find((p) => p.endsWith(".png"));
      const gifAssetPath = assetPaths.find((p) => p.endsWith(".gif"));
      assert.ok(pngAssetPath !== undefined, `${target} png asset`);
      assert.ok(gifAssetPath !== undefined, `${target} gif asset`);
      assert.deepEqual(result.files[pngAssetPath], pngBytes);
      assert.deepEqual(result.files[gifAssetPath], sampleGifBytes);

      const assetsSource = result.files["assets.ts"];
      assert.ok(
        typeof assetsSource === "string",
        `${target} emits assets.ts sidecar`,
      );
      assert.doesNotMatch(source, /node:fs/u);
      assert.match(source, /from "\.\/assets\.ts";/u);
      assert.ok(
        assetsSource.includes(`new URL("./${pngAssetPath}", import.meta.url)`),
        `${target} relative URL for PNG in assets.ts`,
      );
      assert.ok(
        assetsSource.includes(`new URL("./${gifAssetPath}", import.meta.url)`),
        `${target} relative URL for GIF in assets.ts`,
      );
      const webResult = generate(doc, { target, runtime: "web" });
      assert.equal(webResult.files[result.entry], source);
      assert.doesNotMatch(webResult.files["assets.ts"] as string, /node:fs/u);
      assert.match(
        webResult.files["assets.ts"] as string,
        /await fetch\(new URL/u,
      );
      assert.match(source, /rotate:\s*15/u);
      assert.match(source, /opacity:\s*0\.85/u);
      assert.match(source, /style:\s*"dashed"/u);
      assert.match(source, /flipH:\s*true/u);
      assert.match(source, /flipV:\s*true/u);
      assert.match(source, /url:\s*"https:\/\/example\.com"/u);
      if (target === "vanilla") {
        assert.match(source, /crop:\s*\{\s*left:\s*0\.1,\s*top:\s*0\.2\s*\}/u);
        assert.match(source, /\bimage\(/u);
      } else {
        assert.match(source, /crop=\{\{\s*left:\s*0\.1,\s*top:\s*0\.2\s*\}\}/u);
        assert.match(source, /<Image\b/u);
      }
    }
  });

  it("preserves externalUrl images with zero asset files and reports CodegenError with node path on missing or corrupt sources", () => {
    const generate = createCodegen(documentCapabilities);

    const externalDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "ext-slide" }).append(
        image({
          id: "remote-banner",
          src: { externalUrl: "https://assets.example.com/banner.png" },
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 400,
            height: 200,
          },
        }),
      ),
    );
    for (const target of ["vanilla", "react"] as const) {
      const res = generate(externalDoc, { target });
      assert.deepEqual(Object.keys(res.files), [res.entry]);
      assert.match(
        res.files[res.entry] as string,
        /externalUrl:\s*"https:\/\/assets\.example\.com\/banner\.png"/u,
      );
    }

    const stringPathDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s-err" }).append(
        image({
          id: "path-pic",
          src: "/nonexistent/pptxdk-missing-image-file.png" as never,
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 100,
            height: 100,
          },
        }),
      ),
    );
    assert.throws(
      () => generate(stringPathDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s-err]/image[path-pic]@src",
    );

    const corruptBytesDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s-err2" }).append(
        image({
          id: "corrupt-pic",
          src: new Uint8Array([1, 2, 3, 4]),
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 100,
            height: 100,
          },
        }),
      ),
    );
    assert.throws(
      () => generate(corruptBytesDoc, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s-err2]/image[corrupt-pic]@src",
    );

    const urlSourceDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s-err3" }).append(
        image({
          id: "http-url-pic",
          src: new URL("https://example.com/not-local.png") as never,
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 100,
            height: 100,
          },
        }),
      ),
    );
    assert.throws(
      () => generate(urlSourceDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s-err3]/image[http-url-pic]@src",
    );

    const emptyExternalDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s-err4" }).append(
        image({
          id: "empty-ext",
          src: { externalUrl: "" },
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 100,
            height: 100,
          },
        }),
      ),
    );
    assert.throws(
      () => generate(emptyExternalDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s-err4]/image[empty-ext]@src",
    );
  });

  it("extracts style.background image assets via valueSerializers and fails with @style.background on bad sources", () => {
    const pngBytes = createSamplePngBytes();
    const generate = createCodegen(documentCapabilities);

    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(
        text("Card", {
          id: "card-with-bg-img",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 300,
            height: 120,
            background: { image: pngBytes },
          },
        }),
        image({
          id: "shared-with-bg",
          src: pngBytes,
          style: {
            position: "absolute",
            left: 400,
            top: 40,
            width: 120,
            height: 120,
          },
        }),
      ),
    );

    for (const target of ["vanilla", "react"] as const) {
      const res = generate(doc, { target });
      const assetKeys = Object.keys(res.files).filter((k) =>
        k.startsWith("assets/"),
      );
      assert.equal(assetKeys.length, 1, `${target} shared asset dedup`);
      const source = res.files[res.entry] as string;
      assert.match(source, /background:\s*\{\s*image:\s*imageAsset\s*\}/u);
    }

    const badBgImgDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s-bad-bgimg" }).append(
        text("Bad", {
          id: "bad-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 200,
            height: 80,
            background: { image: "/missing/style-bg-img.png" as never },
          },
        }),
      ),
    );
    assert.throws(
      () => generate(badBgImgDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s-bad-bgimg]/text[bad-card]@style.background",
    );
  });
});
