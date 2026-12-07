import assert from "node:assert/strict";

import { zlibSync } from "fflate";
import { describe, it } from "vitest";

import {
  CapabilityError,
  decodePng,
  encodePng,
  encodeRgbaPng,
} from "#/png-codec.ts";
import {
  createBoundedRasterCache,
  decodeImageToPngBytes,
  loadImageDecoders,
} from "#/raster.ts";

const jpeg1x1Base64 =
  "/9j/4AAQSkZJRgABAQAAAQABAAD/2wCEAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRQBAwQEBQQFCQUFCRQNCw0UFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFP/AABEIAAEAAQMBEQACEQEDEQH/xAGiAAABBQEBAQEBAQAAAAAAAAAAAQIDBAUGBwgJCgsQAAIBAwMCBAMFBQQEAAABfQECAwAEEQUSITFBBhNRYQcicRQygZGhCCNCscEVUtHwJDNicoIJChYXGBkaJSYnKCkqNDU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6g4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2drh4uPk5ebn6Onq8fLz9PX29/j5+gEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoLEQACAQIEBAMEBwUEBAABAncAAQIDEQQFITEGEkFRB2FxEyIygQgUQpGhscEJIzNS8BVictEKFiQ04SXxFxgZGiYnKCkqNTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqCg4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2dri4+Tl5ufo6ery8/T19vf4+fr/2gAMAwEAAhEDEQA/AOMr+qz+cj//2Q==";

// 1x1 GIF89a opaque red pixel
const gif1x1Base64 = "R0lGODdhAQABAIABAP8AAP///ywAAAAAAQABAAACAkQBADs=";

const pngSignature = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);

function base64ToBytes(encoded: string): Uint8Array {
  const binary = atob(encoded);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

function withoutGlobalBuffer<T>(fn: () => T): T {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, "Buffer");
  Object.defineProperty(globalThis, "Buffer", {
    value: undefined,
    configurable: true,
    writable: true,
  });
  try {
    return fn();
  } finally {
    if (descriptor !== undefined) {
      Object.defineProperty(globalThis, "Buffer", descriptor);
    }
  }
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function makeChunk(
  type: string,
  data: Uint8Array,
  overrideCrc?: number,
): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  for (let i = 0; i < 4; i += 1) {
    out[4 + i] = type.charCodeAt(i);
  }
  out.set(data, 8);
  view.setUint32(
    8 + data.length,
    overrideCrc ?? crc32(out.subarray(4, 8 + data.length)),
  );
  return out;
}

function makeIhdr(
  width: number,
  height: number,
  bitDepth: number,
  colorType: number,
  options: {
    readonly compression?: number;
    readonly filter?: number;
    readonly interlace?: number;
  } = {},
): Uint8Array {
  const ihdr = new Uint8Array(13);
  const view = new DataView(ihdr.buffer);
  view.setUint32(0, width);
  view.setUint32(4, height);
  ihdr[8] = bitDepth;
  ihdr[9] = colorType;
  ihdr[10] = options.compression ?? 0;
  ihdr[11] = options.filter ?? 0;
  ihdr[12] = options.interlace ?? 0;
  return ihdr;
}

function concatBytes(parts: readonly Uint8Array[]): Uint8Array {
  const total = parts.reduce((sum, part) => sum + part.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}

function buildPng(
  chunks: readonly (readonly [string, Uint8Array, number?])[],
): Uint8Array {
  return concatBytes([
    pngSignature,
    ...chunks.map(([type, data, overrideCrc]) =>
      makeChunk(type, data, overrideCrc),
    ),
  ]);
}

function wrapFilter0Scanlines(
  rows: readonly (readonly number[])[],
): Uint8Array {
  const stride = rows[0]!.length;
  const raw = new Uint8Array(rows.length * (1 + stride));
  for (let y = 0; y < rows.length; y += 1) {
    const base = y * (1 + stride);
    raw[base] = 0;
    raw.set(rows[y]!, base + 1);
  }
  return raw;
}

function paeth(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

describe("Pure Uint8Array PNG codec and raster normalization", () => {
  it("roundtrips encodeRgbaPng / encodePng and decodePng including subarray byteOffset without Buffer", () => {
    withoutGlobalBuffer(() => {
      const pixels = Uint8Array.of(
        255,
        0,
        0,
        255,
        0,
        255,
        0,
        128,
        0,
        0,
        255,
        64,
        17,
        34,
        51,
        0,
      );
      const encoded = encodePng({ width: 2, height: 2, data: pixels });
      assert.deepEqual(encoded, encodeRgbaPng(2, 2, pixels));

      const padded = new Uint8Array(encoded.length + 10);
      padded.set(encoded, 5);
      const sliced = padded.subarray(5, 5 + encoded.length);
      const decoded = decodePng(sliced);
      assert.equal(decoded.width, 2);
      assert.equal(decoded.height, 2);
      assert.deepEqual(decoded.data, pixels);
    });
  });

  it("decodes grayscale PNGs at 1/2/4/8/16-bit depths and honors tRNS transparency", () => {
    withoutGlobalBuffer(() => {
      // 1-bit grayscale 4x1: bits [1, 0, 1, 0] -> 0b1010_0000 = 0xa0
      const gray1 = buildPng([
        ["IHDR", makeIhdr(4, 1, 1, 0)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0xa0]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(gray1).data,
        Uint8Array.of(
          255,
          255,
          255,
          255,
          0,
          0,
          0,
          255,
          255,
          255,
          255,
          255,
          0,
          0,
          0,
          255,
        ),
      );

      // 2-bit grayscale 4x1: samples [0, 1, 2, 3] -> 0b00_01_10_11 = 0x1b
      const gray2 = buildPng([
        ["IHDR", makeIhdr(4, 1, 2, 0)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0x1b]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(gray2).data,
        Uint8Array.of(
          0,
          0,
          0,
          255,
          85,
          85,
          85,
          255,
          170,
          170,
          170,
          255,
          255,
          255,
          255,
          255,
        ),
      );

      // 4-bit grayscale 2x1: samples [0, 15] -> 0x0f
      const gray4 = buildPng([
        ["IHDR", makeIhdr(2, 1, 4, 0)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0x0f]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(gray4).data,
        Uint8Array.of(0, 0, 0, 255, 255, 255, 255, 255),
      );

      // 8-bit grayscale with tRNS sample 0x80
      const gray8 = buildPng([
        ["IHDR", makeIhdr(2, 1, 8, 0)],
        ["tRNS", Uint8Array.of(0x00, 0x80)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0x80, 0x40]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(gray8).data,
        Uint8Array.of(128, 128, 128, 0, 64, 64, 64, 255),
      );

      // 16-bit grayscale with exact 16-bit tRNS key (only 0x1234 is transparent, not 0x1200)
      const gray16 = buildPng([
        ["IHDR", makeIhdr(2, 1, 16, 0)],
        ["tRNS", Uint8Array.of(0x12, 0x34)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0x12, 0x34, 0x12, 0x00]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(gray16).data,
        Uint8Array.of(0x12, 0x12, 0x12, 0, 0x12, 0x12, 0x12, 255),
      );
    });
  });

  it("decodes RGB (8/16-bit + tRNS), GA (8/16-bit), and RGBA (16-bit)", () => {
    withoutGlobalBuffer(() => {
      // 8-bit RGB + tRNS
      const rgb8 = buildPng([
        ["IHDR", makeIhdr(2, 1, 8, 2)],
        ["tRNS", Uint8Array.of(0x00, 10, 0x00, 20, 0x00, 30)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[10, 20, 30, 40, 50, 60]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(rgb8).data,
        Uint8Array.of(10, 20, 30, 0, 40, 50, 60, 255),
      );

      // 16-bit RGB + 16-bit tRNS exact match
      const rgb16 = buildPng([
        ["IHDR", makeIhdr(2, 1, 16, 2)],
        ["tRNS", Uint8Array.of(0xab, 0x01, 0xcd, 0x02, 0xef, 0x03)],
        [
          "IDAT",
          zlibSync(
            wrapFilter0Scanlines([
              [
                0xab, 0x01, 0xcd, 0x02, 0xef, 0x03, 0xab, 0x00, 0xcd, 0x00,
                0xef, 0x00,
              ],
            ]),
          ),
        ],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(rgb16).data,
        Uint8Array.of(0xab, 0xcd, 0xef, 0, 0xab, 0xcd, 0xef, 255),
      );

      // 8-bit GA and 16-bit RGBA
      const ga8 = buildPng([
        ["IHDR", makeIhdr(1, 1, 8, 4)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[99, 123]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(decodePng(ga8).data, Uint8Array.of(99, 99, 99, 123));

      const rgba16 = buildPng([
        ["IHDR", makeIhdr(1, 1, 16, 6)],
        [
          "IDAT",
          zlibSync(
            wrapFilter0Scanlines([
              [0x10, 0xff, 0x20, 0x00, 0x30, 0x55, 0x80, 0x01],
            ]),
          ),
        ],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(rgba16).data,
        Uint8Array.of(0x10, 0x20, 0x30, 0x80),
      );
    });
  });

  it("decodes indexed palette (PLTE + partial tRNS) across 1/2/4/8-bit depths", () => {
    withoutGlobalBuffer(() => {
      const palette = Uint8Array.of(
        255,
        0,
        0,
        0,
        255,
        0,
        0,
        0,
        255,
        200,
        100,
        50,
      );
      const trns = Uint8Array.of(0, 128);

      // 1-bit palette: [1, 0] -> 0x80
      const p1 = buildPng([
        ["IHDR", makeIhdr(2, 1, 1, 3)],
        ["PLTE", palette.subarray(0, 6)],
        ["tRNS", Uint8Array.of(64)],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0x80]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(p1).data,
        Uint8Array.of(0, 255, 0, 255, 255, 0, 0, 64),
      );

      // 2-bit palette: [3, 2, 1, 0] -> 0b11_10_01_00 = 0xe4
      const p2 = buildPng([
        ["IHDR", makeIhdr(4, 1, 2, 3)],
        ["PLTE", palette],
        ["tRNS", trns],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0xe4]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(p2).data,
        Uint8Array.of(
          200,
          100,
          50,
          255,
          0,
          0,
          255,
          255,
          0,
          255,
          0,
          128,
          255,
          0,
          0,
          0,
        ),
      );

      // 4-bit palette: [0, 3, 2] -> [0x03, 0x20]
      const p4 = buildPng([
        ["IHDR", makeIhdr(3, 1, 4, 3)],
        ["PLTE", palette],
        ["tRNS", trns],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0x03, 0x20]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(p4).data,
        Uint8Array.of(255, 0, 0, 0, 200, 100, 50, 255, 0, 0, 255, 255),
      );

      // 8-bit palette
      const p8 = buildPng([
        ["IHDR", makeIhdr(2, 1, 8, 3)],
        ["PLTE", palette],
        ["tRNS", trns],
        ["IDAT", zlibSync(wrapFilter0Scanlines([[0, 3]]))],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(
        decodePng(p8).data,
        Uint8Array.of(255, 0, 0, 0, 200, 100, 50, 255),
      );
    });
  });

  it("unfilters all 5 PNG filter algorithms (None, Sub, Up, Average, Paeth) across multi-row RGBA", () => {
    withoutGlobalBuffer(() => {
      const width = 3;
      const height = 5;
      const bpp = 4;
      const stride = width * bpp;
      const expected = new Uint8Array(height * stride);
      for (let i = 0; i < expected.length; i += 1) {
        expected[i] = (i * 37 + 19) & 0xff;
      }

      const filtered = new Uint8Array(height * (1 + stride));
      for (let y = 0; y < height; y += 1) {
        const filterType = y; // row 0: None, 1: Sub, 2: Up, 3: Average, 4: Paeth
        const rowBase = y * (1 + stride);
        filtered[rowBase] = filterType;
        for (let x = 0; x < stride; x += 1) {
          const cur = expected[y * stride + x]!;
          const a = x >= bpp ? expected[y * stride + x - bpp]! : 0;
          const b = y > 0 ? expected[(y - 1) * stride + x]! : 0;
          const c =
            y > 0 && x >= bpp ? expected[(y - 1) * stride + x - bpp]! : 0;
          let predicted = 0;
          if (filterType === 1) predicted = a;
          else if (filterType === 2) predicted = b;
          else if (filterType === 3) predicted = (a + b) >> 1;
          else if (filterType === 4) predicted = paeth(a, b, c);
          filtered[rowBase + 1 + x] = (cur - predicted) & 0xff;
        }
      }

      const png = buildPng([
        ["IHDR", makeIhdr(width, height, 8, 6)],
        ["IDAT", zlibSync(filtered)],
        ["IEND", new Uint8Array()],
      ]);
      assert.deepEqual(decodePng(png).data, expected);
    });
  });

  it("decodes Adam7 interlaced PNGs including small images with empty passes, multi-IDAT, and ancillary chunks", () => {
    withoutGlobalBuffer(() => {
      const width = 5;
      const height = 4;
      const expected = new Uint8Array(width * height * 4);
      for (let y = 0; y < height; y += 1) {
        for (let x = 0; x < width; x += 1) {
          const i = (y * width + x) * 4;
          expected[i] = (x * 50 + 10) & 0xff;
          expected[i + 1] = (y * 60 + 20) & 0xff;
          expected[i + 2] = (x * 13 + y * 29) & 0xff;
          expected[i + 3] = 200;
        }
      }

      const passes = [
        [0, 8, 0, 8],
        [0, 8, 4, 8],
        [4, 8, 0, 4],
        [0, 4, 2, 4],
        [2, 4, 0, 2],
        [0, 2, 1, 2],
        [1, 2, 0, 1],
      ] as const;

      const passScanlines: Uint8Array[] = [];
      for (const [y0, dy, x0, dx] of passes) {
        const passW = x0 >= width ? 0 : Math.ceil((width - x0) / dx);
        const passH = y0 >= height ? 0 : Math.ceil((height - y0) / dy);
        if (passW === 0 || passH === 0) continue;
        const rowLen = 1 + passW * 4;
        const block = new Uint8Array(passH * rowLen);
        for (let py = 0; py < passH; py += 1) {
          const y = y0 + py * dy;
          block[py * rowLen] = 0;
          for (let px = 0; px < passW; px += 1) {
            const x = x0 + px * dx;
            const srcOffset = (y * width + x) * 4;
            block.set(
              expected.subarray(srcOffset, srcOffset + 4),
              py * rowLen + 1 + px * 4,
            );
          }
        }
        passScanlines.push(block);
      }

      const compressed = zlibSync(concatBytes(passScanlines));
      const splitPoint = Math.floor(compressed.length / 2);

      const interlaced = buildPng([
        ["IHDR", makeIhdr(width, height, 8, 6, { interlace: 1 })],
        ["tEXt", new TextEncoder().encode("Software\0test")],
        ["IDAT", compressed.subarray(0, splitPoint)],
        ["IDAT", compressed.subarray(splitPoint)],
        ["pHYs", Uint8Array.of(0, 0, 11, 19, 0, 0, 11, 19, 1)],
        ["IEND", new Uint8Array()],
      ]);

      const decoded = decodePng(interlaced);
      assert.equal(decoded.width, width);
      assert.equal(decoded.height, height);
      assert.deepEqual(decoded.data, expected);
    });
  });

  it("rejects malformed and corrupt PNGs with CapabilityError(preview-corrupt-image)", () => {
    const valid = encodePng({
      width: 1,
      height: 1,
      data: Uint8Array.of(10, 20, 30, 255),
    });

    const badSig = valid.slice();
    badSig[0] = 0x00;

    const badCrc = valid.slice();
    badCrc[badCrc.length - 13]! ^= 0x01;

    const badFilter = buildPng([
      ["IHDR", makeIhdr(1, 1, 8, 6)],
      ["IDAT", zlibSync(Uint8Array.of(5, 0, 0, 0, 255))],
      ["IEND", new Uint8Array()],
    ]);

    const missingPlte = buildPng([
      ["IHDR", makeIhdr(1, 1, 8, 3)],
      ["IDAT", zlibSync(Uint8Array.of(0, 0))],
      ["IEND", new Uint8Array()],
    ]);

    const badDimensions = buildPng([
      ["IHDR", makeIhdr(0, 1, 8, 6)],
      ["IDAT", zlibSync(new Uint8Array(0))],
      ["IEND", new Uint8Array()],
    ]);

    const unknownCritical = buildPng([
      ["IHDR", makeIhdr(1, 1, 8, 6)],
      ["CRIT", Uint8Array.of(1, 2, 3)],
      ["IDAT", zlibSync(Uint8Array.of(0, 0, 0, 0, 255))],
      ["IEND", new Uint8Array()],
    ]);

    const truncatedPayload = buildPng([
      ["IHDR", makeIhdr(2, 1, 8, 6)],
      ["IDAT", zlibSync(Uint8Array.of(0, 1, 2, 3, 4))],
      ["IEND", new Uint8Array()],
    ]);

    const missingIend = valid.subarray(0, valid.length - 12);

    for (const candidate of [
      Uint8Array.of(),
      badSig,
      badCrc,
      badFilter,
      missingPlte,
      badDimensions,
      unknownCritical,
      truncatedPayload,
      missingIend,
    ]) {
      assert.throws(
        () => decodePng(candidate),
        (err: unknown) =>
          err instanceof CapabilityError &&
          err.code === "preview-corrupt-image",
      );
    }
  });

  it("normalizes PNG, JPEG (with useTArray: true), and GIF in decodeImageToPngBytes without Buffer", async () => {
    const decoders = await loadImageDecoders();
    withoutGlobalBuffer(() => {
      // Non-RGBA indexed 1x1 PNG normalizes cleanly to RGBA PNG
      const indexedPng = buildPng([
        ["IHDR", makeIhdr(1, 1, 8, 3)],
        ["PLTE", Uint8Array.of(12, 34, 56)],
        ["IDAT", zlibSync(Uint8Array.of(0, 0))],
        ["IEND", new Uint8Array()],
      ]);
      const normPng = decodeImageToPngBytes(
        { contentType: "image/png", bytes: indexedPng },
        decoders,
      );
      assert.deepEqual(decodePng(normPng).data, Uint8Array.of(12, 34, 56, 255));

      // JPEG decodes via jpeg-js useTArray: true without Buffer
      const jpegBytes = base64ToBytes(jpeg1x1Base64);
      const normJpeg = decodeImageToPngBytes(
        { contentType: "image/jpeg", bytes: jpegBytes },
        decoders,
      );
      const decodedJpeg = decodePng(normJpeg);
      assert.equal(decodedJpeg.width, 1);
      assert.equal(decodedJpeg.height, 1);

      // GIF decodes first frame without Buffer
      const gifBytes = base64ToBytes(gif1x1Base64);
      const normGif = decodeImageToPngBytes(
        { contentType: "image/gif", bytes: gifBytes },
        decoders,
      );
      assert.deepEqual(decodePng(normGif).data, Uint8Array.of(255, 0, 0, 255));

      // Corrupt image throws preview-corrupt-image
      assert.throws(
        () =>
          decodeImageToPngBytes(
            { contentType: "image/jpeg", bytes: Uint8Array.of(1, 2, 3) },
            decoders,
          ),
        (err: unknown) =>
          err instanceof CapabilityError &&
          err.code === "preview-corrupt-image",
      );
    });
  });

  it("roundtrips deterministic fast-encoded RGBA PNG pixels losslessly", () => {
    const width = 256;
    const height = 128;
    const pixels = new Uint8Array(width * height * 4);
    for (let y = 0; y < height; y += 1) {
      for (let x = 0; x < width; x += 1) {
        const offset = (y * width + x) * 4;
        pixels[offset] = (x * 7 + y * 3) & 0xff;
        pixels[offset + 1] = ((x * 5) ^ (y * 11)) & 0xff;
        pixels[offset + 2] = (x + y * 13) & 0xff;
        pixels[offset + 3] = (x + y) % 17 === 0 ? 128 : 255;
      }
    }

    const first = encodeRgbaPng(width, height, pixels);
    const second = encodeRgbaPng(width, height, pixels);
    assert.deepEqual(first, second);

    const decoded = decodePng(first);
    assert.equal(decoded.width, width);
    assert.equal(decoded.height, height);
    assert.deepEqual(decoded.data, pixels);
  });

  it("caches normalized raster PNG bytes by content digest across independent Uint8Array copies and evicts oldest entries past capacity", async () => {
    const realDecoders = await loadImageDecoders();
    const baseJpeg = base64ToBytes(jpeg1x1Base64);
    let decodeCalls = 0;
    const spyDecoders = {
      jpeg: {
        decode(
          data: Uint8Array,
          opts: Parameters<typeof realDecoders.jpeg.decode>[1],
        ) {
          decodeCalls += 1;
          return realDecoders.jpeg.decode(data, opts);
        },
      },
    };

    // Embed a unique JPEG COM segment right after SOI (FF D8) so each variant has a distinct SHA-256.
    const withJpegComment = (tag: number): Uint8Array => {
      const tagText = `cache-test-${tag}`;
      const commentLen = 2 + tagText.length;
      const out = new Uint8Array(baseJpeg.length + 2 + commentLen);
      out.set(baseJpeg.subarray(0, 2), 0);
      out[2] = 0xff;
      out[3] = 0xfe;
      out[4] = (commentLen >> 8) & 0xff;
      out[5] = commentLen & 0xff;
      for (let i = 0; i < tagText.length; i += 1) {
        out[6 + i] = tagText.charCodeAt(i);
      }
      out.set(baseJpeg.subarray(2), 6 + tagText.length);
      return out;
    };

    const repeatedJpeg = withJpegComment(0);
    const firstNormalized = decodeImageToPngBytes(
      { contentType: "image/jpeg", bytes: new Uint8Array(repeatedJpeg) },
      spyDecoders,
    );
    for (let i = 0; i < 120; i += 1) {
      const nextNormalized = decodeImageToPngBytes(
        { contentType: "image/jpeg", bytes: new Uint8Array(repeatedJpeg) },
        spyDecoders,
      );
      assert.deepEqual(nextNormalized, firstNormalized);
    }
    assert.equal(
      decodeCalls,
      1,
      "Expected 121 independent byte copies of the same JPEG to decode only once",
    );

    // Fill beyond the 128-entry cache cap so the earliest entry is evicted.
    for (let i = 1; i <= 129; i += 1) {
      decodeImageToPngBytes(
        { contentType: "image/jpeg", bytes: withJpegComment(i) },
        spyDecoders,
      );
    }
    const callsBeforeRecheck = decodeCalls;
    decodeImageToPngBytes(
      { contentType: "image/jpeg", bytes: new Uint8Array(repeatedJpeg) },
      spyDecoders,
    );
    assert.equal(
      decodeCalls,
      callsBeforeRecheck + 1,
      "Expected oldest entry to be evicted once cache entry limit is exceeded",
    );

    // Byte-budget eviction, LRU recency refresh, and oversized-entry bypass.
    const cache = createBoundedRasterCache(4, 100);
    const a = new Uint8Array(40).fill(1);
    const b = new Uint8Array(40).fill(2);
    const c = new Uint8Array(40).fill(3);
    cache.set("a", a);
    cache.set("b", b);
    // Touch "a" so "b" becomes least-recently-used.
    assert.equal(cache.get("a"), a);
    // Adding "c" (40B) exceeds 100B budget (40 + 40 + 40 = 120 > 100) and evicts "b".
    cache.set("c", c);
    assert.equal(cache.get("b"), undefined);
    assert.equal(cache.get("a"), a);
    assert.equal(cache.get("c"), c);
    assert.equal(cache.entryCount, 2);
    assert.equal(cache.totalBytes, 80);

    // An oversized entry (> maxBytes) bypasses global cache without evicting existing entries.
    cache.set("oversized", new Uint8Array(101));
    assert.equal(cache.get("oversized"), undefined);
    assert.equal(cache.entryCount, 2);
    assert.equal(cache.totalBytes, 80);
  });
});
