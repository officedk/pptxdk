import assert from "node:assert/strict";
import { createRequire } from "node:module";

import { paintPng } from "@officedk/pptxdk/node";
import {
  linearGradient,
  radialGradient,
} from "@pptxdk/core/capabilities/shape";
import { deck, shape, slide } from "@pptxdk/core/document";
import { decodePng, encodePng } from "@pptxdk/preview/png";
import { createElement, Fragment } from "react";
import { expect } from "vitest";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Shape } from "../../../adapters.ts";
import { Deck, Slide } from "../../../adapters.ts";
import { slideBackgroundVocabularyPages } from "../../shared/test/author-vocabulary.ts";

const require = createRequire(import.meta.url);
const { encode: encodeJpeg } = require("jpeg-js") as typeof import("jpeg-js");

function solidSamplePng(): Uint8Array {
  const image = { width: 4, height: 4, data: new Uint8Array(4 * 4 * 4) };
  for (let i = 0; i < image.data.length; i += 4) {
    image.data[i] = 0x22;
    image.data[i + 1] = 0x44;
    image.data[i + 2] = 0x88;
    image.data[i + 3] = 255;
  }
  return encodePng(image);
}

function solidSampleJpeg(): Uint8Array {
  const image = { width: 4, height: 4, data: new Uint8Array(4 * 4 * 4) };
  for (let i = 0; i < image.data.length; i += 4) {
    image.data[i] = 0xc2;
    image.data[i + 1] = 0x41;
    image.data[i + 2] = 0x0c;
    image.data[i + 3] = 255;
  }
  return new Uint8Array(encodeJpeg(image, 100).data);
}

// Valid 1x1 teal (#0D9488) GIF89a.
const sampleGifBytes = new Uint8Array([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0x0d, 0x94, 0x88,
  0x00, 0x00, 0x00, 0x2c, 0, 0, 0, 0, 1, 0, 1, 0, 0x00, 0x02, 0x02, 0x44, 0x01,
  0x00, 0x3b,
]);

function createCorruptPng(validPng: Uint8Array): Uint8Array {
  const bytes = new Uint8Array(validPng);
  const idat = Buffer.from(bytes).indexOf(Buffer.from("IDAT"));
  bytes[idat + 6] = (bytes[idat + 6] ?? 0) ^ 0xff;
  bytes[idat + 7] = (bytes[idat + 7] ?? 0) ^ 0xff;
  return bytes;
}

function createCorruptJpeg(validJpeg: Uint8Array): Uint8Array {
  const bytes = new Uint8Array(validJpeg);
  const sos = Buffer.from(bytes).indexOf(Buffer.from([0xff, 0xda]));
  const sosLen = ((bytes[sos + 2] ?? 0) << 8) + (bytes[sos + 3] ?? 0);
  const scanStart = sos + 2 + sosLen;
  for (let i = scanStart; i < bytes.length - 4; i++) {
    bytes[i] = 0x55;
  }
  return bytes;
}

const corruptGifBytes = new Uint8Array([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 2, 0, 2, 0, 0x80, 0, 0, 0xff, 0xff, 0xff,
  0x00, 0x00, 0x00, 0x2c, 0, 0, 0, 0, 2, 0, 2, 0, 0x00, 0x02, 0x02, 0xbc, 0x00,
  0x00, 0x3b,
]);

const pngBgBytes = solidSamplePng();
const jpegBgBytes = solidSampleJpeg();
const corruptPngBytes = createCorruptPng(pngBgBytes);
const corruptJpegBytes = createCorruptJpeg(jpegBgBytes);

export const slideBackgroundPositiveScenario: CapabilityScenario = {
  id: "slide-background-variants",
  capability: "slide-background",
  description:
    "Dual-author slide-background scenario covering default white, solid hex, Slide themeOverride scheme colors, linear/radial gradients with alpha, and PNG/JPEG/GIF image backgrounds.",
  visualCheckpoints: [
    "Page 1 (default-white): clean white canvas with centered dark slate square (#0F172A).",
    "Page 2 (solid-navy): deep navy canvas (#1E3A8A) with centered crisp white ellipse.",
    "Page 3 (theme-cream): warm cream canvas (#FEF3C7 via Slide themeOverride lt2) with amber rectangle (#D97706 via accent1).",
    "Page 4 (linear-gradient-bg): horizontal 90deg linear gradient from Slide themeOverride lt2 (#0F172A) to #38BDF8.",
    "Page 5 (radial-gradient-bg): centered radial gradient from #FEF3C7 at center to #1E3A8A at corners.",
    "Page 6 (png-image-bg): deep blue PNG image background (#224488).",
    "Page 7 (jpeg-image-bg): warm rust JPEG image background (#C2410C).",
    "Page 8 (gif-image-bg): teal GIF89a image background (#0D9488).",
  ],
  nativeCheckpoints: [
    "Verify Slide 1 omits <p:bg>, Slides 2-3 emit <a:solidFill>, Slides 4-5 emit <a:gradFill>, and Slides 6-8 emit <a:blipFill> with PNG/JPEG/GIF media.",
  ],
  jsx() {
    const vocabulary = slideBackgroundVocabularyPages("slide-background");
    return createElement(
      Deck,
      {
        width: 480,
        height: 270,
        theme: { colors: { lt2: "#FFFFFF", accent1: "#3B82F6" } },
      },
      createElement(
        Slide,
        { id: "default-white" },
        createElement(Shape, {
          id: "center-rect",
          style: {
            position: "absolute",
            left: 190,
            top: 85,
            width: 100,
            height: 100,
            background: "#0F172A",
          },
        }),
      ),
      createElement(
        Slide,
        { id: "solid-navy", background: { color: "#1E3A8A", alpha: 1 } },
        createElement(Shape, {
          id: "center-oval",
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 160,
            top: 75,
            width: 160,
            height: 120,
            background: "#FFFFFF",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "theme-cream",
          background: "lt2",
          themeOverride: { colors: { lt2: "#FEF3C7", accent1: "#D97706" } },
        },
        createElement(Shape, {
          id: "amber-card",
          style: {
            position: "absolute",
            left: 120,
            top: 75,
            width: 240,
            height: 120,
            background: "accent1",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "linear-gradient-bg",
          themeOverride: { colors: { lt2: "#0F172A" } },
          background: linearGradient(
            90,
            { color: "lt2", position: 0 },
            { color: { color: "#38BDF8", alpha: 0.85 }, position: 1 },
          ),
        },
        createElement(Shape, {
          id: "grad-badge",
          style: {
            position: "absolute",
            left: 190,
            top: 105,
            width: 100,
            height: 60,
            background: "#FFFFFF",
          },
        }),
      ),
      createElement(Slide, {
        id: "radial-gradient-bg",
        background: radialGradient(
          { color: "#FEF3C7", position: 0 },
          { color: "#1E3A8A", position: 1 },
        ),
      }),
      createElement(Slide, {
        id: "png-image-bg",
        background: { image: pngBgBytes },
      }),
      createElement(Slide, {
        id: "jpeg-image-bg",
        background: { image: jpegBgBytes },
      }),
      createElement(Slide, {
        id: "gif-image-bg",
        background: { image: sampleGifBytes },
      }),
      ...vocabulary.map((page) =>
        createElement(Fragment, { key: page.id }, page.jsx),
      ),
    );
  },
  document() {
    const vocabulary = slideBackgroundVocabularyPages("slide-background");
    return deck({
      width: 480,
      height: 270,
      theme: { colors: { lt2: "#FFFFFF", accent1: "#3B82F6" } },
    }).append(
      slide({ id: "default-white" }).append(
        shape({
          id: "center-rect",
          style: {
            position: "absolute",
            left: 190,
            top: 85,
            width: 100,
            height: 100,
            background: "#0F172A",
          },
        }),
      ),
      slide({
        id: "solid-navy",
        background: { color: "#1E3A8A", alpha: 1 },
      }).append(
        shape({
          id: "center-oval",
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 160,
            top: 75,
            width: 160,
            height: 120,
            background: "#FFFFFF",
          },
        }),
      ),
      slide({
        id: "theme-cream",
        background: "lt2",
        themeOverride: { colors: { lt2: "#FEF3C7", accent1: "#D97706" } },
      }).append(
        shape({
          id: "amber-card",
          style: {
            position: "absolute",
            left: 120,
            top: 75,
            width: 240,
            height: 120,
            background: "accent1",
          },
        }),
      ),
      slide({
        id: "linear-gradient-bg",
        themeOverride: { colors: { lt2: "#0F172A" } },
        background: linearGradient(
          90,
          { color: "lt2", position: 0 },
          { color: { color: "#38BDF8", alpha: 0.85 }, position: 1 },
        ),
      }).append(
        shape({
          id: "grad-badge",
          style: {
            position: "absolute",
            left: 190,
            top: 105,
            width: 100,
            height: 60,
            background: "#FFFFFF",
          },
        }),
      ),
      slide({
        id: "radial-gradient-bg",
        background: radialGradient(
          { color: "#FEF3C7", position: 0 },
          { color: "#1E3A8A", position: 1 },
        ),
      }),
      slide({ id: "png-image-bg", background: { image: pngBgBytes } }),
      slide({ id: "jpeg-image-bg", background: { image: jpegBgBytes } }),
      slide({ id: "gif-image-bg", background: { image: sampleGifBytes } }),
      ...vocabulary.map((page) => page.document),
    );
  },
  async assert({ author, preview, resolution, validation }) {
    assert.equal(preview.pages.length, 37, author);
    assert.equal(validation.slides[0]?.background, undefined, author);
    assert.equal(validation.slides[1]?.background?.type, "solid", author);
    assert.equal(validation.slides[2]?.background?.type, "solid", author);
    assert.equal(validation.slides[3]?.background?.type, "gradient", author);
    assert.equal(validation.slides[4]?.background?.type, "gradient", author);
    assert.equal(validation.slides[5]?.background?.type, "image", author);
    assert.equal(validation.slides[6]?.background?.type, "image", author);
    assert.equal(validation.slides[7]?.background?.type, "image", author);

    for (const page of preview.pages) {
      assert.deepEqual(page.errors, [], `${author}: ${page.id}`);
      assert.ok(page.svg?.includes("<svg"), `${author}: ${page.id}`);
    }

    const pngResult = await paintPng(resolution);
    const px = (pageIdx: number, x: number, y: number) => {
      const png = decodePng(pngResult.pages[pageIdx]!.png!);
      const idx = (y * png.width + x) * 4;
      return [...png.data.subarray(idx, idx + 4)];
    };

    assert.deepEqual(px(0, 0, 0), [255, 255, 255, 255]);
    assert.deepEqual(px(1, 0, 0), [0x1e, 0x3a, 0x8a, 255]);
    assert.deepEqual(px(2, 0, 0), [0xfe, 0xf3, 0xc7, 255]);

    // Linear gradient: left edge is dark slate, right edge is sky blue.
    expect(preview.pages[3]?.svg).toContain("<linearGradient");
    const gradLeft = px(3, 2, 135);
    const gradRight = px(3, 477, 135);
    assert.ok(gradLeft[2]! < 100 && gradRight[2]! > 200, author);

    // Radial gradient: center (240, 135) is warm cream, corner (2, 2) is deep navy.
    expect(preview.pages[4]?.svg).toContain("<radialGradient");
    const radCenter = px(4, 240, 135);
    const radCorner = px(4, 2, 2);
    assert.ok(radCenter[0]! > 230 && radCorner[0]! < 50, author);

    // Image backgrounds (PNG, JPEG, GIF)
    assert.deepEqual(px(5, 240, 135), [0x22, 0x44, 0x88, 255]);
    const jpegCenter = px(6, 240, 135);
    assert.ok(
      jpegCenter[0]! > 170 && jpegCenter[1]! < 90 && jpegCenter[2]! < 40,
      author,
    );
    assert.deepEqual(px(7, 240, 135), [0x0d, 0x94, 0x88, 255]);
  },
};

export const slideBackgroundRejectionScenario: CapabilityScenario = {
  id: "slide-background-rejections",
  capability: "slide-background",
  kind: "rejection",
  description:
    "Dual-author negative scenario verifying corrupt PNG, JPEG, and GIF background image streams emit located preview-corrupt-image errors without blocking valid PPTX or sibling pages.",
  visualCheckpoints: [
    "Pages 1-3 (corrupt PNG, JPEG, GIF backgrounds): preview rejected cleanly (`png: undefined`) with located `/background` errors.",
    "Page 4 (solid-ok): dark emerald canvas (#065F46) with centered white rectangle.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX and verify Pages 1-3 retain embedded background image parts while Page 4 retains solid emerald background.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 480, height: 270 },
      createElement(Slide, {
        id: "corrupt-png-bg",
        style: { background: { image: corruptPngBytes } },
      }),
      createElement(Slide, {
        id: "corrupt-jpeg-bg",
        style: { background: { image: corruptJpegBytes } },
      }),
      createElement(Slide, {
        id: "corrupt-gif-bg",
        style: { background: { image: corruptGifBytes } },
      }),
      createElement(
        Slide,
        { id: "solid-ok", background: "#065F46" },
        createElement(Shape, {
          id: "white-card",
          style: {
            position: "absolute",
            left: 140,
            top: 75,
            width: 200,
            height: 120,
            background: "#FFFFFF",
          },
        }),
      ),
    );
  },
  document() {
    return deck({ width: 480, height: 270 }).append(
      slide({
        id: "corrupt-png-bg",
        style: { background: { image: corruptPngBytes } },
      }),
      slide({
        id: "corrupt-jpeg-bg",
        style: { background: { image: corruptJpegBytes } },
      }),
      slide({
        id: "corrupt-gif-bg",
        style: { background: { image: corruptGifBytes } },
      }),
      slide({ id: "solid-ok", background: "#065F46" }).append(
        shape({
          id: "white-card",
          style: {
            position: "absolute",
            left: 140,
            top: 75,
            width: 200,
            height: 120,
            background: "#FFFFFF",
          },
        }),
      ),
    );
  },
  assert({ author, preview, validation }) {
    assert.equal(validation.slides.length, 4, author);
    assert.equal(validation.slides[0]?.background?.type, "image", author);
    assert.equal(validation.slides[1]?.background?.type, "image", author);
    assert.equal(validation.slides[2]?.background?.type, "image", author);
    assert.equal(validation.slides[3]?.background?.type, "solid", author);
    assert.equal(validation.slides[3]?.objects.length, 1, author);

    for (const [idx, id] of [
      [0, "corrupt-png-bg"],
      [1, "corrupt-jpeg-bg"],
      [2, "corrupt-gif-bg"],
    ] as const) {
      const page = preview.pages[idx]!;
      assert.equal(page.svg, undefined, `${author}:${id}`);
      assert.equal(page.errors.length, 1, `${author}:${id}`);
      assert.equal(
        page.errors[0]?.code,
        "preview-corrupt-image",
        `${author}:${id}`,
      );
      assert.equal(
        page.errors[0]?.field,
        "style.background",
        `${author}:${id}`,
      );
      assert.equal(
        page.errors[0]?.path,
        `deck/slide[${id}]/background`,
        `${author}:${id}`,
      );
    }
    assert.ok(preview.pages[3]?.svg?.includes("<svg"), author);
    assert.deepEqual(preview.pages[3]?.errors, [], author);
  },
};
