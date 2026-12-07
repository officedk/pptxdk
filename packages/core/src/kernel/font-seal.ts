import type { Font, FontFace, FontFaceStyle } from "#/kernel/font-schemas.ts";

const sha256Initial = Uint32Array.of(
  0x6a09e667,
  0xbb67ae85,
  0x3c6ef372,
  0xa54ff53a,
  0x510e527f,
  0x9b05688c,
  0x1f83d9ab,
  0x5be0cd19,
);

const sha256K = Uint32Array.of(
  0x428a2f98,
  0x71374491,
  0xb5c0fbcf,
  0xe9b5dba5,
  0x3956c25b,
  0x59f111f1,
  0x923f82a4,
  0xab1c5ed5,
  0xd807aa98,
  0x12835b01,
  0x243185be,
  0x550c7dc3,
  0x72be5d74,
  0x80deb1fe,
  0x9bdc06a7,
  0xc19bf174,
  0xe49b69c1,
  0xefbe4786,
  0x0fc19dc6,
  0x240ca1cc,
  0x2de92c6f,
  0x4a7484aa,
  0x5cb0a9dc,
  0x76f988da,
  0x983e5152,
  0xa831c66d,
  0xb00327c8,
  0xbf597fc7,
  0xc6e00bf3,
  0xd5a79147,
  0x06ca6351,
  0x14292967,
  0x27b70a85,
  0x2e1b2138,
  0x4d2c6dfc,
  0x53380d13,
  0x650a7354,
  0x766a0abb,
  0x81c2c92e,
  0x92722c85,
  0xa2bfe8a1,
  0xa81a664b,
  0xc24b8b70,
  0xc76c51a3,
  0xd192e819,
  0xd6990624,
  0xf40e3585,
  0x106aa070,
  0x19a4c116,
  0x1e376c08,
  0x2748774c,
  0x34b0bcb5,
  0x391c0cb3,
  0x4ed8aa4a,
  0x5b9cca4f,
  0x682e6ff3,
  0x748f82ee,
  0x78a5636f,
  0x84c87814,
  0x8cc70208,
  0x90befffa,
  0xa4506ceb,
  0xbef9a3f7,
  0xc67178f2,
);

const sha256Words = new Uint32Array(64);
const sha256Block = new Uint8Array(64);
const sha256BlockView = new DataView(sha256Block.buffer);

function rotr(value: number, bits: number): number {
  return (value >>> bits) | (value << (32 - bits));
}

function sha256Hex(bytes: Uint8Array): string {
  let h0 = sha256Initial[0]!;
  let h1 = sha256Initial[1]!;
  let h2 = sha256Initial[2]!;
  let h3 = sha256Initial[3]!;
  let h4 = sha256Initial[4]!;
  let h5 = sha256Initial[5]!;
  let h6 = sha256Initial[6]!;
  let h7 = sha256Initial[7]!;

  const len = bytes.byteLength;
  const paddedLen = ((len + 9 + 63) >>> 6) << 6;
  const view = new DataView(bytes.buffer, bytes.byteOffset, len);

  const compress = (blockView: DataView, blockOffset: number): void => {
    for (let i = 0; i < 16; i += 1) {
      sha256Words[i] = blockView.getUint32(blockOffset + i * 4);
    }
    for (let i = 16; i < 64; i += 1) {
      const s0Source = sha256Words[i - 15]!;
      const s1Source = sha256Words[i - 2]!;
      const s0 = rotr(s0Source, 7) ^ rotr(s0Source, 18) ^ (s0Source >>> 3);
      const s1 = rotr(s1Source, 17) ^ rotr(s1Source, 19) ^ (s1Source >>> 10);
      sha256Words[i] =
        (sha256Words[i - 16]! + s0 + sha256Words[i - 7]! + s1) >>> 0;
    }
    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;
    for (let i = 0; i < 64; i += 1) {
      const s1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + s1 + ch + sha256K[i]! + sha256Words[i]!) >>> 0;
      const s0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (s0 + maj) >>> 0;
      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }
    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  };

  const fullBlocksEnd = len & ~63;
  for (let offset = 0; offset < fullBlocksEnd; offset += 64) {
    compress(view, offset);
  }

  const bitLen = len * 8;
  const highBits = Math.floor(bitLen / 0x100000000);
  const lowBits = bitLen >>> 0;
  let cursor = fullBlocksEnd;
  for (
    let blockStart = fullBlocksEnd;
    blockStart < paddedLen;
    blockStart += 64
  ) {
    sha256Block.fill(0);
    if (cursor < len) {
      const remaining = len - cursor;
      sha256Block.set(bytes.subarray(cursor, len), 0);
      sha256Block[remaining] = 0x80;
      cursor = len + 1;
    } else if (cursor === len) {
      sha256Block[0] = 0x80;
      cursor = len + 1;
    }
    if (blockStart + 64 === paddedLen) {
      sha256BlockView.setUint32(56, highBits);
      sha256BlockView.setUint32(60, lowBits);
    }
    compress(sha256BlockView, 0);
  }

  let hex = "";
  for (const word of [h0, h1, h2, h3, h4, h5, h6, h7]) {
    hex += word.toString(16).padStart(8, "0");
  }
  return hex;
}

/** PANOSE and PitchAndFamily classification extracted from an SFNT `OS/2` + `post` table. */
export type FontClassification = {
  readonly panose?: string | undefined;
  readonly pitchFamily: number;
};

/** Internal read-only view of a sealed or unsealed font face's bytes and cached SHA-256 digest. */
export type FontFaceResourceView = {
  readonly bytes: Uint8Array;
  readonly sha256: string;
  readonly panose?: string | undefined;
  readonly pitchFamily?: number | undefined;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
};

/** Pure-JS SFNT/WOFF metadata extracted for font matching and variable-axis checks without `fontkit`. */
export type InspectedFontCandidate =
  | {
      readonly kind: "static";
      readonly weightClass: number;
      readonly style: FontFaceStyle;
      readonly panose?: string | undefined;
      readonly pitchFamily?: number | undefined;
    }
  | {
      readonly kind: "variable";
      readonly weightClass?: number | undefined;
      readonly style: FontFaceStyle;
      readonly wght?:
        | { readonly min: number; readonly max: number }
        | undefined;
      readonly hasItal: boolean;
      readonly hasSlntNegative: boolean;
      readonly panose?: string | undefined;
      readonly pitchFamily?: number | undefined;
    }
  | {
      readonly kind: "unsupported";
    };

/** Callback inspecting a raw font binary's static weight/style or variable axes and classification. */
export type FontCandidateInspector = (
  bytes: Uint8Array,
  knownIdentity?: string,
) => InspectedFontCandidate;

const immutableBytes = new WeakSet<Uint8Array>();
const sha256ByBytes = new WeakMap<Uint8Array, string>();
const classificationByBytes = new WeakMap<
  Uint8Array,
  FontClassification | null
>();
const inspectedCandidateByBytes = new WeakMap<
  Uint8Array,
  InspectedFontCandidate
>();
const sealedFonts = new WeakSet<object>();
const sealedFaceResources = new WeakMap<FontFace, FontFaceResourceView>();

const sansSerifPanoseStyles = new Set([11, 12, 13, 14, 15]);

/** SFNT tables indicating a multi-color font (always unsupported for monochrome outline rendering and embedding). */
export const colorFontTables = [
  "CBDT",
  "CBLC",
  "COLR",
  "CPAL",
  "SVG ",
  "sbix",
] as const;

/**
 * SFNT tables carrying embedded monochrome bitmap strikes (for example Windows Calibri or SimSun).
 * Only rejected when the font lacks monochrome vector outlines (`glyf`, `CFF `, or `CFF2`).
 */
export const monochromeBitmapFontTables = [
  "EBDT",
  "EBLC",
  "EBSC",
  "bdat",
  "bloc",
] as const;

/**
 * Reports whether a font table set represents an unsupported multi-color font or a
 * bitmap-only font with no monochrome vector outlines (`glyf`, `CFF `, or `CFF2`).
 */
export function hasUnsupportedColorOrBitmapTables(
  hasTable: (tag: string) => boolean,
  hasVectorOutlines: boolean,
): boolean {
  if (colorFontTables.some((tag) => hasTable(tag))) {
    return true;
  }
  return (
    !hasVectorOutlines &&
    monochromeBitmapFontTables.some((tag) => hasTable(tag))
  );
}

/** Computes DrawingML `pitchFamily` from 10-byte PANOSE and `post.isFixedPitch`. */
export function computePitchFamilyFromPanose(
  panose: readonly number[] | Uint8Array,
  isFixedPitch: number,
): number {
  const familyType = panose[0] ?? 0;
  const serifStyle = panose[1] ?? 0;
  const proportion = panose[3] ?? 0;
  const fixedPitch = isFixedPitch !== 0 || proportion === 9;
  const family = fixedPitch
    ? 0x30
    : familyType === 2
      ? sansSerifPanoseStyles.has(serifStyle)
        ? 0x20
        : serifStyle >= 2
          ? 0x10
          : 0
      : familyType === 3
        ? 0x40
        : familyType === 4 || familyType === 5
          ? 0x50
          : 0;
  return family | (fixedPitch ? 1 : 2);
}

/** Formats 10-byte `OS/2.panose` as a 20-character uppercase hexadecimal string. */
export function formatPanoseHex(
  panose: readonly number[] | Uint8Array,
): string {
  let out = "";
  for (let index = 0; index < 10; index += 1) {
    out += ((panose[index] ?? 0) & 0xff)
      .toString(16)
      .padStart(2, "0")
      .toUpperCase();
  }
  return out;
}

/**
 * Extracts `OS/2` `panose` and `pitchFamily` from raw SFNT (`.ttf`/`.otf`) bytes using pure
 * `DataView` reads so the kernel layer stays free of `fontkit`.
 */
function parseSfntClassificationUncached(
  bytes: Uint8Array,
): FontClassification | undefined {
  if (bytes.byteLength < 12) return undefined;
  const signature = String.fromCharCode(
    bytes[0]!,
    bytes[1]!,
    bytes[2]!,
    bytes[3]!,
  );
  if (
    signature !== "\0\x01\0\0" &&
    signature !== "true" &&
    signature !== "OTTO"
  ) {
    return undefined;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const numTables = view.getUint16(4);
  if (12 + numTables * 16 > bytes.byteLength) return undefined;
  let os2Offset: number | undefined;
  let os2Length = 0;
  let postOffset: number | undefined;
  let postLength = 0;
  for (let index = 0; index < numTables; index += 1) {
    const record = 12 + index * 16;
    const tag = String.fromCharCode(
      bytes[record]!,
      bytes[record + 1]!,
      bytes[record + 2]!,
      bytes[record + 3]!,
    );
    const offset = view.getUint32(record + 8);
    const length = view.getUint32(record + 12);
    if (offset > bytes.byteLength || length > bytes.byteLength - offset) {
      return undefined;
    }
    if (tag === "OS/2") {
      os2Offset = offset;
      os2Length = length;
    } else if (tag === "post") {
      postOffset = offset;
      postLength = length;
    }
  }
  if (os2Offset === undefined || os2Length < 42) {
    return undefined;
  }
  const panoseBytes = bytes.subarray(os2Offset + 32, os2Offset + 42);
  const isFixedPitch =
    postOffset !== undefined && postLength >= 16
      ? view.getUint32(postOffset + 12)
      : 0;
  return {
    panose: formatPanoseHex(panoseBytes),
    pitchFamily: computePitchFamilyFromPanose(panoseBytes, isFixedPitch),
  };
}

function getOrParseSfntClassification(
  bytes: Uint8Array,
): FontClassification | undefined {
  if (immutableBytes.has(bytes)) {
    const cached = classificationByBytes.get(bytes);
    if (cached !== undefined) {
      return cached ?? undefined;
    }
    const parsed = parseSfntClassificationUncached(bytes);
    classificationByBytes.set(bytes, parsed ?? null);
    return parsed;
  }
  return parseSfntClassificationUncached(bytes);
}

function inspectFontCandidateUncached(
  bytes: Uint8Array,
): InspectedFontCandidate {
  if (bytes.byteLength < 12) return { kind: "unsupported" };
  const signature = String.fromCharCode(
    bytes[0]!,
    bytes[1]!,
    bytes[2]!,
    bytes[3]!,
  );
  if (signature === "wOFF" || signature === "wOF2") {
    return { kind: "unsupported" };
  }
  if (
    signature !== "\0\x01\0\0" &&
    signature !== "true" &&
    signature !== "OTTO"
  ) {
    return { kind: "unsupported" };
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const numTables = view.getUint16(4);
  if (12 + numTables * 16 > bytes.byteLength) {
    return { kind: "unsupported" };
  }
  const tables = new Map<
    string,
    { readonly offset: number; readonly length: number }
  >();
  for (let index = 0; index < numTables; index += 1) {
    const record = 12 + index * 16;
    const tag = String.fromCharCode(
      bytes[record]!,
      bytes[record + 1]!,
      bytes[record + 2]!,
      bytes[record + 3]!,
    );
    const offset = view.getUint32(record + 8);
    const length = view.getUint32(record + 12);
    if (offset > bytes.byteLength || length > bytes.byteLength - offset) {
      return { kind: "unsupported" };
    }
    tables.set(tag, { offset, length });
  }
  const os2 = tables.get("OS/2");
  let weightClass: number | undefined;
  let os2Italic = false;
  let os2Oblique = false;
  if (os2 !== undefined && os2.length >= 10) {
    const rawWeight = view.getUint16(os2.offset + 4);
    if (Number.isInteger(rawWeight) && rawWeight >= 1 && rawWeight <= 1000) {
      weightClass = rawWeight;
    }
  }
  if (os2 !== undefined && os2.length >= 64) {
    const fsSelection = view.getUint16(os2.offset + 62);
    os2Italic = (fsSelection & 0x0001) !== 0;
    os2Oblique = (fsSelection & 0x0200) !== 0;
  }
  const post = tables.get("post");
  const isFixedPitch =
    post !== undefined && post.length >= 16
      ? view.getUint32(post.offset + 12)
      : 0;
  const classification =
    os2 !== undefined && os2.length >= 42
      ? {
          panose: formatPanoseHex(
            bytes.subarray(os2.offset + 32, os2.offset + 42),
          ),
          pitchFamily: computePitchFamilyFromPanose(
            bytes.subarray(os2.offset + 32, os2.offset + 42),
            isFixedPitch,
          ),
        }
      : undefined;
  const italicAngleNonZero =
    post !== undefined &&
    post.length >= 8 &&
    view.getInt32(post.offset + 4) !== 0;
  const style: FontFaceStyle =
    os2Italic || os2Oblique || italicAngleNonZero ? "italic" : "normal";

  const fvar = tables.get("fvar");
  if (fvar === undefined) {
    return weightClass === undefined
      ? { kind: "unsupported" }
      : {
          kind: "static",
          weightClass,
          style,
          ...(classification === undefined ? {} : classification),
        };
  }

  const hasGlyf =
    signature !== "OTTO" &&
    tables.has("glyf") &&
    !tables.has("CFF ") &&
    !tables.has("CFF2");
  const hasVectorOutlines = hasGlyf || tables.has("CFF ") || tables.has("CFF2");
  const hasColorOrBitmap = hasUnsupportedColorOrBitmapTables(
    (tag) => tables.has(tag),
    hasVectorOutlines,
  );
  if (!hasGlyf || hasColorOrBitmap || fvar.length < 16) {
    return { kind: "unsupported" };
  }
  if (view.getUint32(fvar.offset) !== 0x10000) {
    return { kind: "unsupported" };
  }
  const axesOffset = view.getUint16(fvar.offset + 4);
  const axisCount = view.getUint16(fvar.offset + 8);
  const axisSize = view.getUint16(fvar.offset + 10);
  if (
    axisCount === 0 ||
    axisSize < 20 ||
    axesOffset < 16 ||
    axesOffset + axisCount * axisSize > fvar.length
  ) {
    return { kind: "unsupported" };
  }
  const axes = new Map<
    string,
    { readonly min: number; readonly default: number; readonly max: number }
  >();
  for (let index = 0; index < axisCount; index += 1) {
    const record = fvar.offset + axesOffset + index * axisSize;
    const tag = String.fromCharCode(
      bytes[record]!,
      bytes[record + 1]!,
      bytes[record + 2]!,
      bytes[record + 3]!,
    );
    const min = view.getInt32(record + 4) / 65536;
    const defaultValue = view.getInt32(record + 8) / 65536;
    const max = view.getInt32(record + 12) / 65536;
    if (min > defaultValue || defaultValue > max || axes.has(tag)) {
      return { kind: "unsupported" };
    }
    axes.set(tag, { min, default: defaultValue, max });
  }
  const wght = axes.get("wght");
  const ital = axes.get("ital");
  const slnt = axes.get("slnt");
  return {
    kind: "variable",
    weightClass,
    style,
    ...(wght === undefined ? {} : { wght: { min: wght.min, max: wght.max } }),
    hasItal: ital !== undefined && ital.max >= 1 && ital.min <= 0,
    hasSlntNegative: slnt !== undefined && slnt.min < 0 && slnt.max >= 0,
    ...(classification === undefined ? {} : classification),
  };
}

/**
 * Inspects font binary container format, static `OS/2` + `post` descriptors, and `fvar`/`glyf`
 * variable-font capabilities using pure `DataView` reads without loading `fontkit`.
 */
export function inspectFontCandidateBytes(
  bytes: Uint8Array,
): InspectedFontCandidate {
  if (immutableBytes.has(bytes)) {
    const cached = inspectedCandidateByBytes.get(bytes);
    if (cached !== undefined) return cached;
    const parsed = inspectFontCandidateUncached(bytes);
    inspectedCandidateByBytes.set(bytes, parsed);
    return parsed;
  }
  return inspectFontCandidateUncached(bytes);
}

/**
 * Marks an internally owned `Uint8Array` as immutable so `bytesSha256` can memoize its digest
 * across pipeline stages and `snapshotValue` / `readImage` can reuse it zero-copy.
 */
export function markImmutableBytes(bytes: Uint8Array): Uint8Array {
  immutableBytes.add(bytes);
  return bytes;
}

/** Returns `true` when `bytes` is an internal immutable buffer registered with `markImmutableBytes`. */
export function isImmutableBytes(bytes: Uint8Array): boolean {
  return immutableBytes.has(bytes);
}

/**
 * Computes the lowercase hex SHA-256 digest for a `Uint8Array`.
 *
 * Caching in `sha256ByBytes` is restricted to buffers registered via `markImmutableBytes`;
 * unmarked caller-owned buffers are hashed fresh every time to prevent cache poisoning.
 */
export function bytesSha256(bytes: Uint8Array): string {
  if (!immutableBytes.has(bytes)) {
    return sha256Hex(bytes);
  }
  const cached = sha256ByBytes.get(bytes);
  if (cached !== undefined) {
    return cached;
  }
  const digest = sha256Hex(bytes);
  sha256ByBytes.set(bytes, digest);
  return digest;
}

/**
 * Creates a frozen `FontFace` whose private bytes live in a module-private `WeakMap` and whose
 * enumerable `.data` getter returns a fresh defensive `Uint8Array` copy on public reads.
 */
export function createSealedFontFace(input: {
  readonly weight?: number | undefined;
  readonly style?: FontFaceStyle | undefined;
  readonly bytes?: Uint8Array | undefined;
  readonly sha256?: string | undefined;
  readonly panose?: string | undefined;
  readonly pitchFamily?: number | undefined;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
}): FontFace {
  const faceRecord: Record<string, unknown> = {
    ...(input.weight === undefined ? {} : { weight: input.weight }),
    ...(input.style === undefined ? {} : { style: input.style }),
  };

  if (input.bytes !== undefined) {
    const privateBytes = markImmutableBytes(input.bytes);
    const sha256 = input.sha256 ?? bytesSha256(privateBytes);
    sha256ByBytes.set(privateBytes, sha256);
    Object.defineProperty(faceRecord, "data", {
      enumerable: true,
      configurable: false,
      get(): Uint8Array {
        return new Uint8Array(privateBytes);
      },
    });
    const frozenFace = Object.freeze(faceRecord) as FontFace;
    sealedFaceResources.set(frozenFace, {
      bytes: privateBytes,
      sha256,
      ...(input.panose === undefined ? {} : { panose: input.panose }),
      ...(input.pitchFamily === undefined
        ? {}
        : { pitchFamily: input.pitchFamily }),
      ...(input.substitute === undefined
        ? {}
        : { substitute: input.substitute }),
      ...(input.embeddable === undefined
        ? {}
        : { embeddable: input.embeddable }),
    });
    return frozenFace;
  }

  return Object.freeze(faceRecord);
}

/**
 * Marks a frozen `Font` object as sealed so input snapshotting and Zod validation short-circuit
 * in $O(1)$ without adding extra own properties or symbols to the object.
 */
export function markSealedFont(fontValue: Font): Font {
  Object.freeze(fontValue);
  sealedFonts.add(fontValue);
  return fontValue;
}

/** Returns `true` when `value` is a sealed `Font` created by `font()`. */
export function isSealedFont(value: unknown): value is Font {
  return typeof value === "object" && value !== null && sealedFonts.has(value);
}

/**
 * Checks whether a `FontFace` carries binary bytes without triggering the defensive `.data`
 * getter on sealed faces.
 */
export function hasFontFaceBytes(face: FontFace): boolean {
  if (sealedFaceResources.has(face)) {
    return true;
  }
  return face.data !== undefined;
}

/**
 * Returns the internal bytes and metadata for a sealed `FontFace`, or `undefined` if unsealed.
 */
export function peekSealedFontFaceResource(
  face: unknown,
): FontFaceResourceView | undefined {
  return typeof face === "object" && face !== null
    ? sealedFaceResources.get(face)
    : undefined;
}

/**
 * Returns the internal bytes and cached SHA-256 digest for a sealed or unsealed `FontFace`
 * without invoking the public defensive `.data` copy getter on sealed faces.
 */
export function peekFontFaceResource(
  face: FontFace,
): FontFaceResourceView | undefined {
  const sealed = sealedFaceResources.get(face);
  if (sealed !== undefined) {
    return sealed;
  }
  const rawBytes = face.data;
  if (rawBytes === undefined) {
    return undefined;
  }
  return {
    bytes: rawBytes,
    sha256: bytesSha256(rawBytes),
  };
}

/**
 * Returns cached or parsed `OS/2` `panose` and `pitchFamily` metadata for a sealed or unsealed
 * `FontFace` without triggering defensive `.data` copies on sealed faces.
 */
export function peekFontFaceClassification(
  face: FontFace,
): FontClassification | undefined {
  const sealed = sealedFaceResources.get(face);
  if (sealed !== undefined) {
    if (sealed.pitchFamily !== undefined) {
      return {
        ...(sealed.panose === undefined ? {} : { panose: sealed.panose }),
        pitchFamily: sealed.pitchFamily,
      };
    }
    return getOrParseSfntClassification(sealed.bytes);
  }
  const rawBytes = face.data;
  if (rawBytes === undefined) return undefined;
  return getOrParseSfntClassification(rawBytes);
}

/**
 * Resolves `OS/2` classification metadata (`panose` and `pitchFamily`) for a `Font` value,
 * preferring the face matching `(weight, style)`, then `(400, "normal")`, then the first face
 * with classification metadata.
 */
export function resolveFontClassification(
  fontValue: Font,
  weight?: number,
  faceStyle?: FontFaceStyle,
): FontClassification | undefined {
  const faces = fontValue.faces;
  if (faces === undefined || faces.length === 0) return undefined;
  const targetWeight = weight ?? 400;
  const targetStyle = faceStyle ?? "normal";
  const exact = faces.find(
    (candidate) =>
      (candidate.weight ?? 400) === targetWeight &&
      (candidate.style ?? "normal") === targetStyle &&
      peekFontFaceClassification(candidate) !== undefined,
  );
  if (exact !== undefined) {
    return peekFontFaceClassification(exact);
  }
  const regular =
    targetWeight === 400 && targetStyle === "normal"
      ? undefined
      : faces.find(
          (candidate) =>
            (candidate.weight ?? 400) === 400 &&
            (candidate.style ?? "normal") === "normal" &&
            peekFontFaceClassification(candidate) !== undefined,
        );
  if (regular !== undefined) {
    return peekFontFaceClassification(regular);
  }
  for (const candidate of faces) {
    const cls = peekFontFaceClassification(candidate);
    if (cls !== undefined) return cls;
  }
  return undefined;
}
