import assert from "node:assert/strict";

import { paintPng } from "@officedk/pptxdk/node";
import { documentCapabilities } from "@pptxdk/core";
import { preset } from "@pptxdk/core/capabilities/shape";
import { deck, image, shape, slide } from "@pptxdk/core/document";
import {
  layoutStyleKeys,
  parseCapabilityLayoutContract,
  type ObjectCapabilityModule,
} from "@pptxdk/core/kernel";
import { createDeckNode, createSlideNode } from "@pptxdk/core/kernel";
import { type CapabilityModule, CommonNode } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { decodePng, encodePng, type DecodedPng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { createElement } from "react";
import { describe, expect, it } from "vitest";

import { Image } from "../../../adapters.ts";
import { paint } from "../../../adapters.ts";
import { Deck, Slide, expandDocument } from "../../../adapters.ts";

function runDocPreview(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (document: CommonNode) => {
    const resolution = await resolveWith(document);
    return {
      resolution,
      ...(await emit(resolution)),
      ...(await paint(resolution)),
    };
  };
}

function createTwoToneSource(): DecodedPng {
  // Left half (x < 10) is pure red, right half (x >= 10) is pure blue.
  const source = { width: 20, height: 10, data: new Uint8Array(20 * 10 * 4) };
  for (let y = 0; y < 10; y++) {
    for (let x = 0; x < 20; x++) {
      source.data.set(
        x < 10 ? [255, 0, 0, 255] : [0, 0, 255, 255],
        (y * 20 + x) * 4,
      );
    }
  }
  return source;
}

describe("Image static preview positive behaviors", () => {
  it("renders PNG and JPEG with shared imagePlacement (contain, cover, explicit crop), transforms, opacity, and screenGeometry", async () => {
    const { encode } = await import("jpeg-js");
    const source = createTwoToneSource();
    const pngBytes = encodePng(source);
    const jpegBytes = new Uint8Array(encode(source, 100).data);

    const previewDoc = runDocPreview(documentCapabilities);

    for (const [format, bytes] of [
      ["png", pngBytes],
      ["jpeg", jpegBytes],
    ] as const) {
      const mutable = image({
        id: "cropped",
        src: bytes,
        style: {
          position: "absolute",
          left: 10,
          top: 10,
          width: 40,
          height: 40,
        },
        crop: { left: 0.5 },
      });
      const doc = deck({ width: 320, height: 180 }).append(
        slide({ id: `img-${format}`, background: "#FFFFFF" }).append(
          mutable,
          image({
            id: "contained",
            src: bytes,
            fit: "contain",
            style: {
              position: "absolute",
              left: 80,
              top: 10,
              width: 80,
              height: 80,
              rotate: 90,
            },
          }),
          image({
            id: "covered",
            src: bytes,
            fit: "cover",
            style: {
              position: "absolute",
              left: 180,
              top: 10,
              width: 40,
              height: 80,
              flipH: true,
              opacity: 0.5,
            },
          }),
        ),
      );

      const first = await previewDoc(doc);
      const page = first.pages[0]!;
      assert.deepEqual(page.errors, [], format);
      assert.ok(page.svg !== undefined, format);
      expect(page.svg).toContain("<clipPath");
      expect(page.svg).toContain("<image");

      // Explicit crop: left: 0.5 removes red half, center of (10..50, 10..50) = (30, 30) must be blue.
      const firstPng = await paintPng(first.resolution);
      const rendered = decodePng(firstPng.pages[0]!.png!);
      const cropCenter = (30 * rendered.width + 30) * 4;
      assert.ok((rendered.data[cropCenter] ?? 255) < 15, format);
      assert.ok((rendered.data[cropCenter + 2] ?? 0) > 240, format);

      // Contain 20x10 inside 80x80 at (80, 10) -> box { x: 80, y: 30, width: 80, height: 40 }.
      // Rotated 90deg -> bounds width ~ 40, height ~ 80.
      const containedLocator = first.resolution
        .slide(`img-${format}`)
        .get("contained");
      assert.deepEqual(containedLocator.box, {
        x: 80,
        y: 30,
        width: 80,
        height: 40,
      });
      expect(containedLocator.bounds?.width).toBeCloseTo(40, 1);
      expect(containedLocator.bounds?.height).toBeCloseTo(80, 1);

      // Mutate image after preview and verify earlier build & preview remain untouched.
      const prevSvg = page.svg;
      const prevPptx = first.pptx.slice();
      mutable.set({ crop: { right: 0.5 } });
      const second = await previewDoc(doc);
      assert.equal(first.pages[0]?.svg, prevSvg);
      assert.deepEqual(first.pptx, prevPptx);
      assert.notEqual(second.pages[0]?.svg, prevSvg);
      const secondPng = await paintPng(second.resolution);
      const updatedRendered = decodePng(secondPng.pages[0]!.png!);
      assert.ok((updatedRendered.data[cropCenter] ?? 0) > 240, format);
      assert.ok((updatedRendered.data[cropCenter + 2] ?? 255) < 15, format);
    }

    // JSX entry produces valid image preview via same formal pipeline.
    const jsxDoc = await expandDocument(
      createElement(
        Deck,
        { width: 200, height: 120 },
        createElement(
          Slide,
          { id: "jsx-img" },
          createElement(Image, {
            id: "photo",
            src: pngBytes,
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 60,
              height: 60,
            },
            fit: "contain",
          }),
        ),
      ),
    );
    const jsxPreview = await previewDoc(jsxDoc);
    assert.deepEqual(jsxPreview.pages[0]?.errors, []);
    assert.deepEqual(jsxPreview.resolution.slide("jsx-img").get("photo").box, {
      x: 20,
      y: 35,
      width: 60,
      height: 30,
    });
  });

  it("renders GIF87a/89a first frame including GCT, LCT, GCE transparency, and interlacing", async () => {
    const previewDoc = runDocPreview(documentCapabilities);

    // Independent known-good 1x1 white GIF89a with GCT.
    const gif1x1White = new Uint8Array(
      Buffer.from(
        "47494638396101000100800000ffffff0000002c00000000010001000002024401003b",
        "hex",
      ),
    );

    // Build an 8x8 interlaced GIF89a with LCT and GCE transparent index 0:
    // Pass 0 (y=0), Pass 1 (y=4), Pass 2 (y=2,6), Pass 3 (y=1,3,5,7).
    // Row 0 = color 1 (red #FF0000), Row 1 = color 0 (transparent), Rows 2..7 = color 2 (blue #0000FF).
    const lzwEncodeMin2 = (pixels: readonly number[]): Uint8Array => {
      const bytes: number[] = [];
      let bitBuf = 0;
      let bitCount = 0;
      const pushCode = (code: number, width: number) => {
        bitBuf |= code << bitCount;
        bitCount += width;
        while (bitCount >= 8) {
          bytes.push(bitBuf & 0xff);
          bitBuf >>>= 8;
          bitCount -= 8;
        }
      };
      // Reset dictionary every few pixels to keep 3-bit codes simple and deterministic.
      pushCode(4, 3); // clear
      for (const p of pixels) {
        pushCode(p, 3);
        pushCode(4, 3); // clear so code size remains 3 bits
      }
      pushCode(5, 3); // EOI
      if (bitCount > 0) bytes.push(bitBuf & 0xff);
      return new Uint8Array(bytes);
    };

    const interlaceRows = [0, 4, 2, 6, 1, 3, 5, 7];
    const rowColor = (y: number) => (y === 0 ? 1 : y === 1 ? 0 : 2);
    const interlacedPixels: number[] = [];
    for (const y of interlaceRows) {
      for (let x = 0; x < 8; x += 1) {
        interlacedPixels.push(rowColor(y));
      }
    }
    const compressedInterlaced = lzwEncodeMin2(interlacedPixels);
    const gifInterlaced = new Uint8Array([
      // Header GIF89a + LSD 8x8 (no GCT: packed = 0x00)
      0x47,
      0x49,
      0x46,
      0x38,
      0x39,
      0x61,
      8,
      0,
      8,
      0,
      0x00,
      0,
      0,
      // GCE: transparent flag=1, transparent index=0
      0x21,
      0xf9,
      0x04,
      0x01,
      0x00,
      0x00,
      0x00,
      0x00,
      // Image descriptor 8x8, LCT=1 (4 colors -> 0x81), Interlace=1 (0x40) => packed = 0xC1
      0x2c,
      0,
      0,
      0,
      0,
      8,
      0,
      8,
      0,
      0xc1,
      // LCT (4 RGB entries)
      0,
      0,
      0, // 0: transparent
      255,
      0,
      0, // 1: red
      0,
      0,
      255, // 2: blue
      0,
      255,
      0, // 3: green
      // LZW min code size = 2
      0x02,
      compressedInterlaced.length,
      ...compressedInterlaced,
      0x00, // sub-block terminator
      0x3b, // trailer
    ]);

    // GIF87a 2x2 solid green (#00AA00) with GCT.
    const compressed87a = lzwEncodeMin2([1, 1, 1, 1]);
    const gif87a = new Uint8Array([
      0x47,
      0x49,
      0x46,
      0x38,
      0x37,
      0x61,
      2,
      0,
      2,
      0,
      0x81,
      0,
      0,
      0,
      0,
      0,
      0,
      170,
      0,
      0,
      0,
      0,
      0,
      0,
      0,
      0x2c,
      0,
      0,
      0,
      0,
      2,
      0,
      2,
      0,
      0x00,
      0x02,
      compressed87a.length,
      ...compressed87a,
      0x00,
      0x3b,
    ]);

    // GIF89a with a Comment Extension block (0x21 0xFE) and non-transparent GCE (transparentFlag = 0).
    const gifWithCommentAndOpaqueGce = new Uint8Array([
      0x47,
      0x49,
      0x46,
      0x38,
      0x39,
      0x61,
      2,
      0,
      2,
      0,
      0x81,
      0,
      0,
      0,
      0,
      255, // color 0: blue
      255,
      255,
      0, // color 1: yellow
      0,
      0,
      0,
      0,
      0,
      0,
      // Comment extension: 'TEST'
      0x21,
      0xfe,
      0x04,
      0x54,
      0x45,
      0x53,
      0x54,
      0x00,
      // GCE with transparentFlag = 0 (packed = 0x00)
      0x21,
      0xf9,
      0x04,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      // Image descriptor 2x2
      0x2c,
      0,
      0,
      0,
      0,
      2,
      0,
      2,
      0,
      0x00,
      0x02,
      compressed87a.length,
      ...compressed87a,
      0x00,
      0x3b,
    ]);

    const doc = deck({ width: 240, height: 120 }).append(
      slide({ id: "gifs", background: "#10B981" }).append(
        image({
          id: "gif-white",
          src: gif1x1White,
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 40,
            height: 40,
          },
        }),
        image({
          id: "gif-interlaced",
          src: gifInterlaced,
          style: {
            position: "absolute",
            left: 60,
            top: 10,
            width: 80,
            height: 80,
          },
        }),
        image({
          id: "gif-87a",
          src: gif87a,
          style: {
            position: "absolute",
            left: 160,
            top: 10,
            width: 40,
            height: 40,
          },
        }),
        image({
          id: "gif-comment-opaque",
          src: gifWithCommentAndOpaqueGce,
          style: {
            position: "absolute",
            left: 160,
            top: 60,
            width: 40,
            height: 40,
          },
        }),
      ),
    );
    const result = await previewDoc(doc);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    const page = result.pages[0]!;
    assert.deepEqual(page.errors, []);
    assert.ok(page.svg?.includes("<svg"));
    const pngResult = await paintPng(result.resolution);
    const rendered = decodePng(pngResult.pages[0]!.png!);
    const px = (x: number, y: number) => [
      ...rendered.data.subarray(
        (y * rendered.width + x) * 4,
        (y * rendered.width + x) * 4 + 4,
      ),
    ];
    // 1x1 white GIF at (10..50, 10..50)
    assert.deepEqual(px(30, 30), [255, 255, 255, 255]);
    // Interlaced 8x8 scaled to 80x80 at (60, 10):
    // Row 0 -> y in 10..19 is red (#FF0000)
    const row0 = px(100, 11);
    assert.ok(row0[0]! > 240 && row0[1]! < 20 && row0[2]! < 20);
    // Row 1 -> y in 20..29 is transparent, revealing slide background #10B981
    const row1 = px(100, 25);
    assert.ok(row1[0]! < 80 && row1[1]! > 150 && row1[2]! > 100);
    // Row 2 -> y in 30..39 is blue (#0000FF)
    const row2 = px(100, 35);
    assert.ok(row2[0]! < 40 && row2[1]! < 60 && row2[2]! > 220);
    // GIF87a green (#00AA00) at (160..200, 10..50)
    assert.deepEqual(px(180, 30), [0, 170, 0, 255]);
    // GIF89a with comment extension & opaque GCE yellow (#FFFF00) at (160..200, 60..100)
    assert.deepEqual(px(180, 80), [255, 255, 0, 255]);
  });

  it("renders preset and custom geometry masks, dashed/dotted borders, boxShadow, softEdge, and opacity without double-applying border alpha", async () => {
    const { encode } = await import("jpeg-js");
    const source = createTwoToneSource();
    const pngBytes = encodePng(source);
    const jpegBytes = new Uint8Array(encode(source, 100).data);

    // 1x1 solid red GIF89a.
    const gifRedBytes = new Uint8Array(
      Buffer.from(
        "47494638396101000100800000ff00000000002c00000000010001000002024401003b",
        "hex",
      ),
    );

    const previewDoc = runDocPreview(documentCapabilities);

    // Separate fill=false stroke=true path should be stroked but NOT added to <clipPath>.
    const multiSubpathMask = [
      {
        commands: [
          { op: "M" as const, x: 0, y: 0 },
          { op: "L" as const, x: 10, y: 0 },
          { op: "L" as const, x: 5, y: 10 },
          { op: "Z" as const },
        ],
        fill: true,
        stroke: true,
      },
      {
        commands: [
          { op: "M" as const, x: 1, y: 9 },
          { op: "L" as const, x: 9, y: 9 },
        ],
        fill: false,
        stroke: true,
      },
    ];

    const doc = deck({ width: 480, height: 240 }).append(
      slide({ id: "image-masks-and-effects", background: "#FFFFFF" }).append(
        // 1. Ellipse mask + dashed border + boxShadow on PNG
        image({
          id: "ellipse-dashed-shadow",
          src: pngBytes,
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 100,
            height: 80,
            border: { color: "#1E293B", width: 3, style: "dashed" },
            boxShadow: { color: "#000000", blur: 6, distance: 6, angle: 45 },
          },
        }),
        // 2. Adjusted roundRect mask + dotted border on JPEG
        image({
          id: "roundrect-dotted",
          src: jpegBytes,
          geometry: preset("roundRect", { adj: 25000 }),
          style: {
            position: "absolute",
            left: 150,
            top: 20,
            width: 100,
            height: 80,
            border: { color: "#DC2626", width: 2, style: "dotted" },
          },
        }),
        // 3. SoftEdge + opacity on GIF
        image({
          id: "gif-softedge-opacity",
          src: gifRedBytes,
          geometry: "diamond",
          style: {
            position: "absolute",
            left: 280,
            top: 20,
            width: 90,
            height: 80,
            softEdge: 8,
            opacity: 0.6,
          },
        }),
        // 4. Custom multi-path mask (one fill=false stroke=true subpath) + flipH + rotate
        image({
          id: "custom-mask-transformed",
          src: pngBytes,
          geometry: {
            type: "custom",
            width: 10,
            height: 10,
            paths: multiSubpathMask,
          },
          style: {
            position: "absolute",
            left: 20,
            top: 130,
            width: 100,
            height: 80,
            flipH: true,
            rotate: 15,
            border: { color: "#0F766E", width: 2, style: "solid" },
          },
        }),
        // 5. SmileyFace preset (contains fill="none" mouth arc) with solid border
        image({
          id: "smiley-mask",
          src: pngBytes,
          geometry: "smileyFace",
          style: {
            position: "absolute",
            left: 160,
            top: 130,
            width: 90,
            height: 80,
            border: { color: "#0F172A", width: 2 },
          },
        }),
      ),
    );

    const result = await previewDoc(doc);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    const page = result.pages[0]!;
    assert.deepEqual(page.errors, []);
    assert.ok(page.svg !== undefined);
    expect(page.svg).toContain("<clipPath");
    expect(page.svg).toContain("stroke-dasharray=");
    expect(page.svg).toContain("<feDropShadow");
    expect(page.svg).toContain("<mask");

    const pngResult = await paintPng(result.resolution);
    const rendered = decodePng(pngResult.pages[0]!.png!);
    const px = (x: number, y: number) => [
      ...rendered.data.subarray(
        (y * rendered.width + x) * 4,
        (y * rendered.width + x) * 4 + 4,
      ),
    ];
    // Corner (22, 22) outside ellipse mask must stay white (not filled by image).
    const outsideEllipse = px(22, 22);
    assert.ok(
      outsideEllipse[0]! > 240 &&
        outsideEllipse[1]! > 240 &&
        outsideEllipse[2]! > 240,
    );
    // Center of left half of ellipse (45, 60) must be red from two-tone PNG.
    const insideEllipseLeft = px(45, 60);
    assert.ok(insideEllipseLeft[0]! > 220 && insideEllipseLeft[2]! < 30);
    // Center of right half of ellipse (95, 60) must be blue.
    const insideEllipseRight = px(95, 60);
    assert.ok(insideEllipseRight[2]! > 220 && insideEllipseRight[0]! < 30);
    // GIF diamond with opacity 0.6 over white at center (325, 60) must be blended pink-red (R=255, G/B around 102).
    const gifCenter = px(325, 60);
    assert.ok(gifCenter[0]! > 240 && gifCenter[1]! > 70 && gifCenter[1]! < 150);
  });

  it("rejects only corrupt PNG/JPEG/GIF pixel streams with preview-corrupt-image while preserving valid sibling pages", async () => {
    const { encode } = await import("jpeg-js");
    const previewDoc = runDocPreview(documentCapabilities);

    const validSource = createTwoToneSource();
    const validPng = encodePng(validSource);
    const validJpeg = new Uint8Array(encode(validSource, 90).data);

    // Valid PNG header/chunks with corrupted IDAT compressed data.
    const corruptPng = new Uint8Array(validPng);
    const idatOffset = Buffer.from(corruptPng).indexOf(Buffer.from("IDAT"));
    corruptPng[idatOffset + 6] = (corruptPng[idatOffset + 6] ?? 0) ^ 0xff;
    corruptPng[idatOffset + 7] = (corruptPng[idatOffset + 7] ?? 0) ^ 0xff;

    // Valid JPEG framing (SOI, SOF, SOS, EOI) with corrupted entropy-coded scan stream.
    const corruptJpeg = new Uint8Array(validJpeg);
    const sosOffset = Buffer.from(corruptJpeg).indexOf(
      Buffer.from([0xff, 0xda]),
    );
    const sosLength =
      ((corruptJpeg[sosOffset + 2] ?? 0) << 8) +
      (corruptJpeg[sosOffset + 3] ?? 0);
    const scanStart = sosOffset + 2 + sosLength;
    for (let i = scanStart; i < corruptJpeg.length - 4; i++) {
      corruptJpeg[i] = 0x55;
    }

    // Valid GIF framing (GIF89a 2x2) with invalid LZW code (> nextCode).
    const corruptGif = new Uint8Array([
      0x47,
      0x49,
      0x46,
      0x38,
      0x39,
      0x61,
      2,
      0,
      2,
      0,
      0x80,
      0,
      0,
      0xff,
      0xff,
      0xff,
      0x00,
      0x00,
      0x00,
      0x2c,
      0,
      0,
      0,
      0,
      2,
      0,
      2,
      0,
      0x00,
      0x02,
      0x02,
      0xbc, // first 3-bit code is 4 (clear), next is 7 (> nextCode=6)!
      0x00,
      0x00,
      0x3b,
    ]);

    const cases: readonly {
      readonly label: string;
      readonly node: ReturnType<typeof image>;
      readonly format: "png" | "jpeg" | "gif";
    }[] = [
      {
        label: "corrupt-png",
        node: image({
          id: "bad",
          src: corruptPng,
          style: { position: "absolute", left: 10, top: 10 },
        }),
        format: "png",
      },
      {
        label: "corrupt-jpeg",
        node: image({
          id: "bad",
          src: corruptJpeg,
          style: { position: "absolute", left: 10, top: 10 },
        }),
        format: "jpeg",
      },
      {
        label: "corrupt-gif",
        node: image({
          id: "bad",
          src: corruptGif,
          style: { position: "absolute", left: 10, top: 10 },
        }),
        format: "gif",
      },
    ];

    for (const item of cases) {
      const result = await previewDoc(
        deck({ width: 200, height: 120 }).append(
          slide({ id: "bad-page" }).append(item.node),
          slide({ id: "ok-sibling" }).append(
            image({
              id: "ok-img",
              src: validPng,
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 60,
                height: 30,
              },
            }),
          ),
        ),
      );
      const validation = await validatePptx(result.pptx);
      assert.deepEqual(validation.errors, [], item.label);
      assert.equal(result.pages[0]?.svg, undefined, item.label);
      assert.equal(result.pages[0]?.page, 1, item.label);
      assert.equal(
        result.pages[0]?.errors[0]?.code,
        "preview-corrupt-image",
        item.label,
      );
      assert.match(
        result.pages[0]?.errors[0]?.path ?? "",
        /image\[bad\]/,
        item.label,
      );
      const diag = result.pages[0]?.errors[0];
      assert.ok(diag?.code === "preview-corrupt-image");
      assert.equal(diag.format, item.format, item.label);
      assert.ok(result.pages[1]?.svg?.includes("<svg"), item.label);
      assert.deepEqual(result.pages[1]?.errors, [], item.label);
    }
  });

  it("renders deterministic placeholders for external linked images with zero preview errors", async () => {
    const previewDoc = runDocPreview(documentCapabilities);
    const result = await previewDoc(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1", background: "#FFFFFF" }).append(
          image({
            id: "ext-hero",
            src: { externalUrl: "https://cdn.example.com/hero.png" },
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 160,
              height: 90,
            },
          }),
        ),
      ),
    );
    const page = result.pages[0]!;
    assert.deepEqual(page.errors, []);
    assert.deepEqual(page.placeholders, [
      {
        id: "ext-hero",
        path: "deck/slide[s1]/image[ext-hero]",
        url: "https://cdn.example.com/hero.png",
      },
    ]);
    assert.deepEqual(result.resolution.slide("s1").get("ext-hero").image, {
      kind: "external",
      id: "ext-hero",
      path: "deck/slide[s1]/image[ext-hero]",
      url: "https://cdn.example.com/hero.png",
      placeholder: {
        id: "ext-hero",
        path: "deck/slide[s1]/image[ext-hero]",
        url: "https://cdn.example.com/hero.png",
      },
    });
    assert.ok(typeof page.svg === "string" && page.svg.includes("<svg"));
  });

  it("rasterizes extreme parallax image/shape coordinates and degenerate SVG clips/gradients safely without native SIGABRT", async () => {
    const degenerateSvgCapability: ObjectCapabilityModule = {
      declaration: "degenerate-svg-probe",
      bind: (input, context) => ({
        contract: parseCapabilityLayoutContract({
          nativeKind: "sp",
          props: input.props,
          allowedStyleKeys: new Set(layoutStyleKeys),
          path: context.path,
        }),
        resolve: (ctx) => ({
          observation: {
            id: ctx.id,
            kind: "degenerate-svg-probe",
            name: "degenerate-svg-probe",
            ...(ctx.layoutBox === undefined ? {} : { box: ctx.layoutBox }),
          },
          extensions: [],
          emit: () => ({ xml: "" }),
          paint: ({ slideNumber, objectId }) => ({
            svg: `<defs><clipPath id="deg-zero-${slideNumber}-${objectId}"><rect x="10" y="10" width="0" height="40"/></clipPath><clipPath id="deg-off-${slideNumber}-${objectId}"><rect x="10000" y="0" width="100" height="100"/></clipPath><clipPath id="deg-local-${slideNumber}-${objectId}"><rect x="0" y="0" width="80" height="80"/></clipPath><linearGradient id="deg-grad-${slideNumber}-${objectId}" gradientUnits="objectBoundingBox" x1="0.5" y1="0.5" x2="0.5" y2="0.5"><stop offset="0%" stop-color="#000000"/><stop offset="100%" stop-color="#16A34A"/></linearGradient></defs><rect clip-path="url(#deg-zero-${slideNumber}-${objectId})" x="0" y="0" width="80" height="80" fill="#DC2626"/><rect clip-path="url(#deg-off-${slideNumber}-${objectId})" x="10000" y="0" width="100" height="100" fill="#DC2626"/><g transform="translate(100000000 0)"><rect clip-path="url(#deg-local-${slideNumber}-${objectId})" x="0" y="0" width="80" height="80" fill="#DC2626"/></g><rect x="20" y="20" width="120" height="60" fill="url(#deg-grad-${slideNumber}-${objectId})"/>`,
          }),
        }),
      }),
    };

    const resolveWith = createResolver([
      ...documentCapabilities,
      degenerateSvgCapability,
    ]);
    const samplePngBytes = encodePng(createTwoToneSource());
    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "parallax-and-degenerate", background: "#FFFFFF" }).append(
        // Extreme parallax image spanning far beyond slide canvas with pattern-filled shape and off-canvas image.
        image({
          id: "parallax-img",
          src: samplePngBytes,
          style: {
            position: "absolute",
            left: -50000,
            top: 0,
            width: 100000,
            height: 180,
          },
        }),
        image({
          id: "offcanvas-img",
          src: samplePngBytes,
          style: {
            position: "absolute",
            left: 10000,
            top: 20,
            width: 120,
            height: 80,
          },
        }),
        shape({
          id: "parallax-pattern-shape",
          style: {
            position: "absolute",
            left: -50000,
            top: 120,
            width: 100000,
            height: 40,
            background: {
              image: samplePngBytes,
            },
          },
        }),
        new CommonNode("degenerate-svg-probe", "degenerate-svg-probe", {
          id: "probe",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 120,
            height: 60,
          },
        }),
      ),
    );

    const resolution = await resolveWith(doc);
    const painted = await paint(resolution);
    const page = painted.pages[0]!;
    assert.deepEqual(page.errors, []);
    assert.ok(page.svg?.includes("<svg"));
    const pngPainted = await paintPng(resolution);
    assert.ok(
      pngPainted.pages[0]?.png instanceof Uint8Array &&
        pngPainted.pages[0].png.length > 0,
    );
    const rendered = decodePng(pngPainted.pages[0].png);
    assert.equal(rendered.width, 320);
    assert.equal(rendered.height, 180);
    // Degenerate zero-length gradient fallback (#16A34A) painted cleanly inside (40, 40).
    const idx = (40 * rendered.width + 40) * 4;
    assert.deepEqual(
      [...rendered.data.subarray(idx, idx + 4)],
      [0x16, 0xa3, 0x4a, 255],
    );
  });

  it("keeps single-use images as plain <image> and deduplicates repeated raster resources via PaintContext.registerRasterResource", async () => {
    // Part A: real imageCapability across single-use (> 4 KB) vs multi-use slides.
    const noisy = { width: 64, height: 64, data: new Uint8Array(64 * 64 * 4) };
    let state = 0x12345678;
    for (let i = 0; i < noisy.data.length; i += 4) {
      state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
      noisy.data[i] = 220;
      noisy.data[i + 1] = state & 0x3f;
      noisy.data[i + 2] = (state >>> 8) & 0x3f;
      noisy.data[i + 3] = 255;
    }
    const largeRealPng = encodePng(noisy);
    assert.ok(
      largeRealPng.byteLength > 4096,
      "real PNG fixture exceeds 4 KB so legacy threshold would have rewritten single-use slide",
    );

    const resolveReal = createResolver(documentCapabilities);
    const twoSlideDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "s-single" }).append(
        image({
          id: "solo",
          src: largeRealPng,
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 64,
            height: 64,
          },
        }),
      ),
      slide({ id: "s-shared" }).append(
        image({
          id: "dup-1",
          src: largeRealPng,
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 64,
            height: 64,
          },
        }),
        image({
          id: "dup-2",
          src: largeRealPng,
          style: {
            position: "absolute",
            left: 120,
            top: 20,
            width: 96,
            height: 64,
          },
        }),
      ),
    );
    const realResolution = await resolveReal(twoSlideDoc);
    const realPainted = await paint(realResolution);
    const realPngPainted = await paintPng(realResolution);
    const singlePage = realPainted.pages[0]!;
    const sharedPage = realPainted.pages[1]!;

    assert.deepEqual(singlePage.errors, []);
    assert.ok(singlePage.svg !== undefined);
    assert.equal(singlePage.svg.includes("shared-img-"), false);
    assert.equal(singlePage.svg.includes("<use"), false);
    assert.equal((singlePage.svg.match(/<image\b/gu) ?? []).length, 1);

    assert.deepEqual(sharedPage.errors, []);
    assert.ok(
      sharedPage.svg !== undefined &&
        realPngPainted.pages[1]?.png !== undefined,
    );
    assert.equal(sharedPage.svg.includes('id="shared-img-s2-1"'), true);
    assert.equal((sharedPage.svg.match(/<image\b/gu) ?? []).length, 1);
    assert.equal((sharedPage.svg.match(/<use\b/gu) ?? []).length, 2);
    const sharedPng = decodePng(realPngPainted.pages[1].png);
    const firstCenter = (52 * sharedPng.width + 52) * 4;
    const secondCenter = (52 * sharedPng.width + 168) * 4;
    assert.ok((sharedPng.data[firstCenter] ?? 0) > 200);
    assert.ok((sharedPng.data[secondCenter] ?? 0) > 200);

    // Part B: 120 repeated 3.6 MB raster layers stay well below V8 string limits and encode once.
    const minimalPng = Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR42mP8z8AAAAMBAQAY3Y2wAAAAAElFTkSuQmCC",
      "base64",
    );
    const payloadLen = 3_600_000;
    const largePng = new Uint8Array(minimalPng.byteLength + 12 + payloadLen);
    const iendOffset = minimalPng.byteLength - 12;
    largePng.set(minimalPng.subarray(0, iendOffset), 0);
    new DataView(largePng.buffer).setUint32(iendOffset, payloadLen);
    largePng.set([0x74, 0x45, 0x58, 0x74], iendOffset + 4);
    largePng.set(minimalPng.subarray(iendOffset), iendOffset + 12 + payloadLen);

    const repeatedImageCapability: ObjectCapabilityModule = {
      declaration: "repeated-raster",
      bind: (input, context) => ({
        contract: parseCapabilityLayoutContract({
          nativeKind: "sp",
          props: input.props,
          allowedStyleKeys: new Set(layoutStyleKeys),
          path: context.path,
        }),
        resolve: (ctx) => ({
          observation: {
            id: 1,
            kind: "repeated-raster",
            name: "repeated-raster",
            ...(ctx.layoutBox === undefined ? {} : { box: ctx.layoutBox }),
          },
          extensions: [],
          emit: () => ({ xml: "" }),
          paint: (paintContext) => {
            const href = paintContext.registerRasterResource({
              contentType: "image/png",
              bytes: largePng,
            });
            return {
              svg: `<image x="10" y="10" width="20" height="20" preserveAspectRatio="none" href="${href}"/>`,
            };
          },
        }),
      }),
    };
    const resolve = createResolver([repeatedImageCapability]);
    const doc = createDeckNode({ width: 320, height: 180 }).append(
      createSlideNode({ id: "s1" }).append(
        ...Array.from(
          { length: 120 },
          (_, i) =>
            new CommonNode("repeated-raster", "repeated-raster", {
              id: `img-${i}`,
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 20,
                height: 20,
              },
            }),
        ),
      ),
    );
    const resolution = await resolve(doc);
    const rendered = await paint(resolution);
    const page = rendered.pages[0]!;
    assert.deepEqual(page.errors, []);
    assert.ok(page.svg !== undefined && page.svg.length < 6_000_000);
    const pngRendered = await paintPng(resolution);
    assert.ok(
      pngRendered.pages[0]?.png !== undefined &&
        pngRendered.pages[0].png.byteLength > 0,
    );
    const decoded = decodePng(pngRendered.pages[0].png);
    assert.equal(decoded.width, 320);
    assert.equal(decoded.height, 180);
  });
});
