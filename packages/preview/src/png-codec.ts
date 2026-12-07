import { CapabilityError, encodeRgbaPng } from "@pptxdk/core/kernel";
import { unzlibSync } from "fflate";

export { CapabilityError, encodeRgbaPng };

export type DecodedPng = {
  readonly width: number;
  readonly height: number;
  readonly data: Uint8Array;
};

type IhdrHeader = {
  readonly width: number;
  readonly height: number;
  readonly bitDepth: number;
  readonly colorType: number;
  readonly channels: number;
  readonly interlace: number;
};

const pngSignature = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);

const adam7Passes = [
  [0, 8, 0, 8],
  [0, 8, 4, 8],
  [4, 8, 0, 4],
  [0, 4, 2, 4],
  [2, 4, 0, 2],
  [0, 2, 1, 2],
  [1, 2, 0, 1],
] as const;

const singlePass = [[0, 1, 0, 1]] as const;

const allowedColorBitDepths: Readonly<
  Record<
    number,
    { readonly channels: number; readonly depths: ReadonlySet<number> }
  >
> = {
  0: { channels: 1, depths: new Set([1, 2, 4, 8, 16]) },
  2: { channels: 3, depths: new Set([8, 16]) },
  3: { channels: 1, depths: new Set([1, 2, 4, 8]) },
  4: { channels: 2, depths: new Set([8, 16]) },
  6: { channels: 4, depths: new Set([8, 16]) },
};

const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n += 1) {
  let c = n;
  for (let k = 0; k < 8; k += 1) {
    c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  crcTable[n] = c >>> 0;
}

function corruptPng(message: string): never {
  throw new CapabilityError("preview-corrupt-image", message);
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    crc = crcTable[(crc ^ bytes[i]!) & 0xff]! ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function paethPredictor(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

function readChunkType(bytes: Uint8Array, offset: number): string {
  let out = "";
  for (let i = 0; i < 4; i += 1) {
    const code = bytes[offset + i]!;
    const isUpper = code >= 65 && code <= 90;
    const isLower = code >= 97 && code <= 122;
    if (!isUpper && !isLower) {
      corruptPng("Failed to decode PNG image: invalid chunk type");
    }
    out += String.fromCharCode(code);
  }
  return out;
}

function parseIhdr(payload: Uint8Array): IhdrHeader {
  if (payload.length !== 13) {
    corruptPng("Failed to decode PNG image: invalid IHDR length");
  }
  const view = new DataView(
    payload.buffer,
    payload.byteOffset,
    payload.byteLength,
  );
  const width = view.getUint32(0);
  const height = view.getUint32(4);
  const bitDepth = payload[8]!;
  const colorType = payload[9]!;
  const compression = payload[10]!;
  const filter = payload[11]!;
  const interlace = payload[12]!;

  if (
    width === 0 ||
    width > 0x7fffffff ||
    height === 0 ||
    height > 0x7fffffff ||
    compression !== 0 ||
    filter !== 0 ||
    (interlace !== 0 && interlace !== 1)
  ) {
    corruptPng("Failed to decode PNG image: unsupported IHDR parameters");
  }

  const spec = allowedColorBitDepths[colorType];
  if (spec === undefined || !spec.depths.has(bitDepth)) {
    corruptPng(
      `Failed to decode PNG image: unsupported colorType=${colorType} bitDepth=${bitDepth}`,
    );
  }

  return {
    width,
    height,
    bitDepth,
    colorType,
    channels: spec.channels,
    interlace,
  };
}

function concatBytes(
  chunks: readonly Uint8Array[],
  totalLength: number,
): Uint8Array {
  if (chunks.length === 1) return chunks[0]!;
  const merged = new Uint8Array(totalLength);
  let offset = 0;
  for (const chunk of chunks) {
    merged.set(chunk, offset);
    offset += chunk.length;
  }
  return merged;
}

function scaleLowDepthGray(sample: number, bitDepth: number): number {
  switch (bitDepth) {
    case 1:
      return sample * 255;
    case 2:
      return sample * 85;
    case 4:
      return sample * 17;
    default:
      return sample;
  }
}

function unfilterScanline(
  filterType: number,
  rawRow: Uint8Array,
  prevRow: Uint8Array,
  currRow: Uint8Array,
  bpp: number,
): void {
  const rowBytes = currRow.length;
  switch (filterType) {
    case 0:
      currRow.set(rawRow);
      return;
    case 1:
      for (let i = 0; i < rowBytes; i += 1) {
        const a = i >= bpp ? currRow[i - bpp]! : 0;
        currRow[i] = (rawRow[i]! + a) & 0xff;
      }
      return;
    case 2:
      for (let i = 0; i < rowBytes; i += 1) {
        currRow[i] = (rawRow[i]! + prevRow[i]!) & 0xff;
      }
      return;
    case 3:
      for (let i = 0; i < rowBytes; i += 1) {
        const a = i >= bpp ? currRow[i - bpp]! : 0;
        const b = prevRow[i]!;
        currRow[i] = (rawRow[i]! + ((a + b) >>> 1)) & 0xff;
      }
      return;
    case 4:
      for (let i = 0; i < rowBytes; i += 1) {
        const a = i >= bpp ? currRow[i - bpp]! : 0;
        const b = prevRow[i]!;
        const c = i >= bpp ? prevRow[i - bpp]! : 0;
        currRow[i] = (rawRow[i]! + paethPredictor(a, b, c)) & 0xff;
      }
      return;
    default:
      corruptPng(
        `Failed to decode PNG image: invalid scanline filter ${filterType}`,
      );
  }
}

function writeRowPixels(
  row: Uint8Array,
  header: IhdrHeader,
  passWidth: number,
  y: number,
  x0: number,
  dx: number,
  out: Uint8Array,
  plte: Uint8Array | undefined,
  trns: Uint8Array | undefined,
): void {
  const { width, bitDepth, colorType } = header;
  const rowView =
    bitDepth === 16
      ? new DataView(row.buffer, row.byteOffset, row.byteLength)
      : undefined;

  if (colorType === 3) {
    const palette = plte!;
    const paletteCount = palette.length / 3;
    const samplesPerByte = 8 / bitDepth;
    const mask = (1 << bitDepth) - 1;
    for (let px = 0; px < passWidth; px += 1) {
      const bitShift = 8 - bitDepth - (px % samplesPerByte) * bitDepth;
      const index = (row[Math.floor(px / samplesPerByte)]! >>> bitShift) & mask;
      if (index >= paletteCount) {
        corruptPng("Failed to decode PNG image: palette index out of range");
      }
      const pOffset = index * 3;
      const outOffset = (y * width + x0 + px * dx) * 4;
      out[outOffset] = palette[pOffset]!;
      out[outOffset + 1] = palette[pOffset + 1]!;
      out[outOffset + 2] = palette[pOffset + 2]!;
      out[outOffset + 3] =
        trns !== undefined && index < trns.length ? trns[index]! : 255;
    }
    return;
  }

  if (colorType === 0) {
    const transparentSample =
      trns !== undefined ? (trns[0]! << 8) | trns[1]! : undefined;
    if (bitDepth === 16) {
      for (let px = 0; px < passWidth; px += 1) {
        const rawSample = rowView!.getUint16(px * 2);
        const gray = rawSample >>> 8;
        const outOffset = (y * width + x0 + px * dx) * 4;
        out[outOffset] = gray;
        out[outOffset + 1] = gray;
        out[outOffset + 2] = gray;
        out[outOffset + 3] = rawSample === transparentSample ? 0 : 255;
      }
      return;
    }
    const samplesPerByte = 8 / bitDepth;
    const mask = (1 << bitDepth) - 1;
    for (let px = 0; px < passWidth; px += 1) {
      const bitShift = 8 - bitDepth - (px % samplesPerByte) * bitDepth;
      const rawSample =
        (row[Math.floor(px / samplesPerByte)]! >>> bitShift) & mask;
      const gray = scaleLowDepthGray(rawSample, bitDepth);
      const outOffset = (y * width + x0 + px * dx) * 4;
      out[outOffset] = gray;
      out[outOffset + 1] = gray;
      out[outOffset + 2] = gray;
      out[outOffset + 3] = rawSample === transparentSample ? 0 : 255;
    }
    return;
  }

  if (colorType === 2) {
    const tr = trns !== undefined ? (trns[0]! << 8) | trns[1]! : undefined;
    const tg = trns !== undefined ? (trns[2]! << 8) | trns[3]! : undefined;
    const tb = trns !== undefined ? (trns[4]! << 8) | trns[5]! : undefined;
    if (bitDepth === 16) {
      for (let px = 0; px < passWidth; px += 1) {
        const base = px * 6;
        const r16 = rowView!.getUint16(base);
        const g16 = rowView!.getUint16(base + 2);
        const b16 = rowView!.getUint16(base + 4);
        const outOffset = (y * width + x0 + px * dx) * 4;
        out[outOffset] = r16 >>> 8;
        out[outOffset + 1] = g16 >>> 8;
        out[outOffset + 2] = b16 >>> 8;
        out[outOffset + 3] = r16 === tr && g16 === tg && b16 === tb ? 0 : 255;
      }
      return;
    }
    for (let px = 0; px < passWidth; px += 1) {
      const base = px * 3;
      const r = row[base]!;
      const g = row[base + 1]!;
      const b = row[base + 2]!;
      const outOffset = (y * width + x0 + px * dx) * 4;
      out[outOffset] = r;
      out[outOffset + 1] = g;
      out[outOffset + 2] = b;
      out[outOffset + 3] = r === tr && g === tg && b === tb ? 0 : 255;
    }
    return;
  }

  if (colorType === 4) {
    if (bitDepth === 16) {
      for (let px = 0; px < passWidth; px += 1) {
        const gray = row[px * 4]!;
        const alpha = row[px * 4 + 2]!;
        const outOffset = (y * width + x0 + px * dx) * 4;
        out[outOffset] = gray;
        out[outOffset + 1] = gray;
        out[outOffset + 2] = gray;
        out[outOffset + 3] = alpha;
      }
      return;
    }
    for (let px = 0; px < passWidth; px += 1) {
      const gray = row[px * 2]!;
      const alpha = row[px * 2 + 1]!;
      const outOffset = (y * width + x0 + px * dx) * 4;
      out[outOffset] = gray;
      out[outOffset + 1] = gray;
      out[outOffset + 2] = gray;
      out[outOffset + 3] = alpha;
    }
    return;
  }

  // colorType === 6 (RGBA)
  if (bitDepth === 16) {
    for (let px = 0; px < passWidth; px += 1) {
      const base = px * 8;
      const outOffset = (y * width + x0 + px * dx) * 4;
      out[outOffset] = row[base]!;
      out[outOffset + 1] = row[base + 2]!;
      out[outOffset + 2] = row[base + 4]!;
      out[outOffset + 3] = row[base + 6]!;
    }
    return;
  }
  if (dx === 1 && x0 === 0) {
    out.set(row, y * width * 4);
    return;
  }
  for (let px = 0; px < passWidth; px += 1) {
    const base = px * 4;
    const outOffset = (y * width + x0 + px * dx) * 4;
    out[outOffset] = row[base]!;
    out[outOffset + 1] = row[base + 1]!;
    out[outOffset + 2] = row[base + 2]!;
    out[outOffset + 3] = row[base + 3]!;
  }
}

/**
 * Decodes a PNG byte sequence to straight 8-bit RGBA pixels using pure `Uint8Array` primitives.
 * Throws `CapabilityError("preview-corrupt-image")` on malformed signatures, CRCs, chunks, or streams.
 */
export function decodePng(bytes: Uint8Array): DecodedPng {
  if (bytes.length < pngSignature.length) {
    corruptPng("Failed to decode PNG image: truncated signature");
  }
  for (let i = 0; i < pngSignature.length; i += 1) {
    if (bytes[i] !== pngSignature[i]) {
      corruptPng("Failed to decode PNG image: invalid PNG signature");
    }
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let offset = pngSignature.length;
  let header: IhdrHeader | undefined;
  let plte: Uint8Array | undefined;
  let trns: Uint8Array | undefined;
  const idatChunks: Uint8Array[] = [];
  let idatTotalLength = 0;
  let seenNonIdatAfterIdat = false;
  let seenIend = false;

  while (offset < bytes.length) {
    if (offset + 12 > bytes.length) {
      corruptPng("Failed to decode PNG image: truncated chunk header");
    }
    const chunkLength = view.getUint32(offset);
    if (chunkLength > 0x7fffffff || offset + 12 + chunkLength > bytes.length) {
      corruptPng("Failed to decode PNG image: truncated chunk payload");
    }
    const type = readChunkType(bytes, offset + 4);
    const payload = bytes.subarray(offset + 8, offset + 8 + chunkLength);
    const expectedCrc = view.getUint32(offset + 8 + chunkLength);
    const actualCrc = crc32(
      bytes.subarray(offset + 4, offset + 8 + chunkLength),
    );
    if (expectedCrc !== actualCrc) {
      corruptPng(`Failed to decode PNG image: CRC mismatch in ${type} chunk`);
    }

    if (header === undefined) {
      if (type !== "IHDR") {
        corruptPng("Failed to decode PNG image: IHDR must be the first chunk");
      }
      header = parseIhdr(payload);
    } else if (type === "IHDR") {
      corruptPng("Failed to decode PNG image: duplicate IHDR chunk");
    } else if (type === "PLTE") {
      if (
        plte !== undefined ||
        idatChunks.length > 0 ||
        trns !== undefined ||
        header.colorType === 0 ||
        header.colorType === 4 ||
        payload.length === 0 ||
        payload.length % 3 !== 0 ||
        payload.length > 256 * 3
      ) {
        corruptPng("Failed to decode PNG image: invalid PLTE chunk");
      }
      plte = payload;
    } else if (type === "tRNS") {
      if (trns !== undefined || idatChunks.length > 0) {
        corruptPng(
          "Failed to decode PNG image: misplaced or duplicate tRNS chunk",
        );
      }
      if (header.colorType === 0 && payload.length !== 2) {
        corruptPng("Failed to decode PNG image: invalid grayscale tRNS chunk");
      } else if (header.colorType === 2 && payload.length !== 6) {
        corruptPng("Failed to decode PNG image: invalid RGB tRNS chunk");
      } else if (
        header.colorType === 3 &&
        (plte === undefined ||
          payload.length === 0 ||
          payload.length > plte.length / 3)
      ) {
        corruptPng("Failed to decode PNG image: invalid palette tRNS chunk");
      } else if (header.colorType === 4 || header.colorType === 6) {
        corruptPng(
          "Failed to decode PNG image: tRNS disallowed for alpha color types",
        );
      }
      trns = payload;
    } else if (type === "IDAT") {
      if (seenNonIdatAfterIdat) {
        corruptPng("Failed to decode PNG image: non-consecutive IDAT chunk");
      }
      idatChunks.push(payload);
      idatTotalLength += payload.length;
    } else if (type === "IEND") {
      if (chunkLength !== 0) {
        corruptPng("Failed to decode PNG image: non-empty IEND chunk");
      }
      seenIend = true;
      break;
    } else {
      const isCritical = (bytes[offset + 4]! & 0x20) === 0;
      if (isCritical) {
        corruptPng(
          `Failed to decode PNG image: unsupported critical chunk ${type}`,
        );
      }
      if (idatChunks.length > 0) {
        seenNonIdatAfterIdat = true;
      }
    }

    offset += 12 + chunkLength;
  }

  if (header === undefined || !seenIend || idatChunks.length === 0) {
    corruptPng("Failed to decode PNG image: missing required PNG chunks");
  }
  if (header.colorType === 3 && plte === undefined) {
    corruptPng("Failed to decode PNG image: palette image missing PLTE chunk");
  }

  let decompressed: Uint8Array;
  try {
    decompressed = unzlibSync(concatBytes(idatChunks, idatTotalLength));
  } catch (error) {
    corruptPng(
      error instanceof Error
        ? `Failed to decode PNG image: ${error.message}`
        : "Failed to decode PNG image: invalid zlib stream",
    );
  }

  const bitsPerPixel = header.channels * header.bitDepth;
  const bpp = Math.max(1, Math.ceil(bitsPerPixel / 8));
  const passes = header.interlace === 1 ? adam7Passes : singlePass;

  let expectedRawLength = 0;
  for (const [y0, dy, x0, dx] of passes) {
    const passW = x0 >= header.width ? 0 : Math.ceil((header.width - x0) / dx);
    const passH =
      y0 >= header.height ? 0 : Math.ceil((header.height - y0) / dy);
    if (passW > 0 && passH > 0) {
      const rowBytes = Math.ceil((passW * bitsPerPixel) / 8);
      expectedRawLength += passH * (1 + rowBytes);
    }
  }
  if (decompressed.length !== expectedRawLength) {
    corruptPng(
      `Failed to decode PNG image: expected ${expectedRawLength} scanline bytes, got ${decompressed.length}`,
    );
  }

  const pixelByteCount = header.width * header.height * 4;
  if (!Number.isSafeInteger(pixelByteCount)) {
    corruptPng("Failed to decode PNG image: image dimensions exceed safe size");
  }
  const rgba = new Uint8Array(pixelByteCount);
  let cursor = 0;

  for (const [y0, dy, x0, dx] of passes) {
    const passW = x0 >= header.width ? 0 : Math.ceil((header.width - x0) / dx);
    const passH =
      y0 >= header.height ? 0 : Math.ceil((header.height - y0) / dy);
    if (passW === 0 || passH === 0) continue;

    const rowBytes = Math.ceil((passW * bitsPerPixel) / 8);
    let prevRow = new Uint8Array(rowBytes);
    let currRow = new Uint8Array(rowBytes);

    for (let py = 0; py < passH; py += 1) {
      const filterType = decompressed[cursor]!;
      const rawRow = decompressed.subarray(cursor + 1, cursor + 1 + rowBytes);
      cursor += 1 + rowBytes;

      unfilterScanline(filterType, rawRow, prevRow, currRow, bpp);
      writeRowPixels(
        currRow,
        header,
        passW,
        y0 + py * dy,
        x0,
        dx,
        rgba,
        plte,
        trns,
      );

      const swap = prevRow;
      prevRow = currRow;
      currRow = swap;
    }
  }

  return { width: header.width, height: header.height, data: rgba };
}

/** Convenience wrapper encoding an RGBA buffer object into an 8-bit deterministic PNG. */
export function encodePng(image: {
  readonly width: number;
  readonly height: number;
  readonly data: Uint8Array;
}): Uint8Array {
  return encodeRgbaPng(image.width, image.height, image.data);
}
