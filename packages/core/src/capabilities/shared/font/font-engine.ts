// oxlint-disable-next-line typescript/triple-slash-reference -- Loads ambient Uint8Array fontkit types across source-condition workspace consumers without @types/node.
/// <reference path="./fontkit.d.ts" />
import { unzlibSync } from "fflate";
import * as fontkit from "fontkit";
import * as hb from "harfbuzzjs";

import {
  bytesSha256,
  CapabilityError,
  computePitchFamilyFromPanose,
  formatPanoseHex,
  inspectFontCandidateBytes,
  normalizeFontFamily,
  peekFontFaceResource,
  type Font,
  type FontCandidateInspector,
  type FontEmbeddingMode,
  type FontFaceStyle,
  type FontFace,
  type InspectedFontCandidate,
} from "#/kernel/capability.ts";
import { hasUnsupportedColorOrBitmapTables } from "#/kernel/font-seal.ts";
import { packSfnt } from "#/kernel/sfnt.ts";

import type {} from "./emscripten.d.ts";
import { instantiateFont, subsetFont } from "./font-subset.ts";
import { instanceNames, unicodeNameLocale } from "./instance-names.ts";

/** Normalizes a font family name for case-insensitive, whitespace-collapsed lookup. */
export function fontFamilyKey(value: string): string {
  return normalizeFontFamily(value).toLowerCase();
}

type FontBinaryFormat = "TTF" | "CFF" | "WOFF" | "WOFF2";

type SfntTableRecord = {
  readonly offset: number;
  readonly length: number;
};

type SfntDirectory = {
  readonly signature: string;
  readonly tables: ReadonlyMap<string, SfntTableRecord>;
};

type FontkitExtras = {
  readonly post?: { readonly isFixedPitch?: number };
  readonly directory?: { readonly tables?: Record<string, unknown> };
  readonly name?: {
    readonly records?: {
      readonly fontFamily?: Readonly<Record<string, unknown>>;
      readonly preferredFamily?: Readonly<Record<string, unknown>>;
    };
  };
};

type UnicodeFontNames = {
  readonly legacyFamilies: ReadonlySet<string>;
  readonly legacyFamilyKeys: ReadonlySet<string>;
  readonly preferredFamilies: ReadonlySet<string>;
  readonly preferredFamilyKeys: ReadonlySet<string>;
  readonly primaryLegacyFamily: string | undefined;
  readonly eotNames: readonly {
    readonly id: number;
    readonly locale: string;
    readonly encodingID: number;
    readonly text: string;
    readonly priority: number;
  }[];
  readonly nameTableError: string | undefined;
};

type CachedHarfBuzzFace = {
  readonly blob: hb.Blob;
  readonly face: hb.Face;
  readonly font: hb.Font;
};

type ParsedFontBinary = {
  readonly identity: string;
  readonly bytes: Uint8Array;
  readonly format: FontBinaryFormat;
  readonly font: fontkit.Font;
  readonly sfnt: SfntDirectory | undefined;
  readonly names: UnicodeFontNames;
  readonly hasGlyf: boolean;
  readonly hasFvar: boolean;
  readonly axes: ReadonlyMap<string, VariationAxis>;
  readonly hasColorOrBitmapTable: boolean;
  readonly hasOs2: boolean;
  readonly weightClass: number | undefined;
  readonly style: FontFaceStyle;
  readonly os2Bold: boolean;
  readonly isItalic: boolean;
  readonly fsType: number | undefined;
  readonly unitsPerEm: number;
  readonly ascent: number;
  readonly descent: number;
  readonly lineGap: number;
  readonly underlineThickness: number;
  readonly underlinePosition: number;
  readonly yStrikeoutSize: number;
  readonly yStrikeoutPosition: number;
  readonly panose?: string | undefined;
  readonly pitchFamily: number;
  readonly charset: number;
  hbEntry: CachedHarfBuzzFace | undefined;
  unkernedAdvanceCache?: Map<number, number>;
};

/** Publicly exposed measurement & outline handle returned by the font deep module. */
export type FontMeasureFace = {
  readonly identity: string;
  readonly unitsPerEm: number;
  readonly ascent: number;
  readonly descent: number;
  readonly lineGap: number;
  readonly underlineThickness: number;
  readonly underlinePosition: number;
  readonly yStrikeoutSize: number;
  readonly yStrikeoutPosition: number;
  readonly os2Bold: boolean;
  readonly hasColorOrBitmapTable: boolean;
};

export type FontResourceDescriptor = {
  readonly family: string;
  readonly weight: number;
  readonly style: FontFaceStyle;
  readonly substitute: boolean;
  readonly data: Uint8Array;
  readonly identity: string;
};

export type ShapedOutlineGlyph = {
  readonly path: string;
  readonly xAdvance: number;
  readonly xOffset: number;
  readonly yOffset: number;
  readonly cluster: number;
  readonly isSpace: boolean;
};

export type CheckedEmbeddableTrueType = {
  readonly identity: string;
  readonly primaryLegacyFamily: string | undefined;
  readonly weightClass: number;
  readonly fsType: number;
  readonly os2Bold: boolean;
  readonly isItalic: boolean;
  readonly panose?: string | undefined;
  readonly pitchFamily: number;
  readonly charset: number;
};

export type FontEmbeddingContext = {
  readonly family: string;
  readonly weight: number;
  readonly style: FontFaceStyle;
  readonly path?: string;
};

export type ImportedEmbeddedFontInfo = {
  readonly familyMatches: boolean;
  readonly weight: number | undefined;
  readonly style: FontFaceStyle | undefined;
};

const parsedFontCache = new Map<string, ParsedFontBinary>();
const measureFaceCache = new WeakMap<FontMeasureFace, ParsedFontBinary>();

const staticInstances = new Map<
  string,
  { bytes: Uint8Array; sha256: string }
>();

let sharedHbBuffer: hb.Buffer | undefined;
let sharedHbBufferBusy = false;

function withHbBuffer<T>(fn: (buffer: hb.Buffer) => T): T {
  if (!sharedHbBufferBusy) {
    sharedHbBufferBusy = true;
    sharedHbBuffer ??= new hb.Buffer();
    try {
      return fn(sharedHbBuffer);
    } finally {
      sharedHbBuffer.reset();
      sharedHbBufferBusy = false;
    }
  }
  const buffer = new hb.Buffer();
  try {
    return fn(buffer);
  } finally {
    buffer.reset();
  }
}

function readSfntDirectoryAt(
  bytes: Uint8Array,
  headerOffset: number,
): SfntDirectory {
  if (headerOffset < 0 || headerOffset + 12 > bytes.byteLength) {
    throw new Error("Font data is shorter than the 12-byte SFNT header");
  }
  const signature = String.fromCharCode(
    ...bytes.subarray(headerOffset, headerOffset + 4),
  );
  if (
    signature !== "\0\x01\0\0" &&
    signature !== "true" &&
    signature !== "OTTO"
  ) {
    throw new Error("Font data is not a valid SFNT file");
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const count = view.getUint16(headerOffset + 4);
  if (headerOffset + 12 + count * 16 > bytes.byteLength) {
    throw new Error("Font SFNT table directory is incomplete");
  }
  const tables = new Map<string, SfntTableRecord>();
  for (let index = 0; index < count; index += 1) {
    const record = headerOffset + 12 + index * 16;
    const tag = String.fromCharCode(...bytes.subarray(record, record + 4));
    const offset = view.getUint32(record + 8);
    const length = view.getUint32(record + 12);
    if (offset > bytes.byteLength || length > bytes.byteLength - offset) {
      throw new Error(`Font table ${tag} exceeds file boundaries`);
    }
    tables.set(tag, { offset, length });
  }
  return { signature, tables };
}

function readSfntDirectory(bytes: Uint8Array): SfntDirectory {
  return readSfntDirectoryAt(bytes, 0);
}

function tryReadSfntDirectory(bytes: Uint8Array): SfntDirectory | undefined {
  if (bytes.byteLength < 12) return undefined;
  const signature = String.fromCharCode(...bytes.subarray(0, 4));
  if (
    signature !== "\0\x01\0\0" &&
    signature !== "true" &&
    signature !== "OTTO"
  ) {
    return undefined;
  }
  return readSfntDirectory(bytes);
}

function hasMappedGlyph(font: fontkit.Font, codePoint: number): boolean {
  if (!font.hasGlyphForCodePoint(codePoint)) return false;
  // fontkit returns null from glyphForCodePoint when a bitmap-only font lacks glyf/CFF tables.
  const glyph = font.glyphForCodePoint(codePoint) as
    | { readonly id: number }
    | null
    | undefined;
  return glyph == null || glyph.id !== 0;
}

function isItalicFontkit(font: fontkit.Font): boolean {
  const os2 = font["OS/2"];
  return (
    Boolean(os2?.fsSelection?.italic) ||
    Boolean(os2?.fsSelection?.oblique) ||
    font.italicAngle !== 0
  );
}

const utf16BeDecoder = new TextDecoder("utf-16be");
const eotRequiredNameIds = new Set([1, 2, 4, 5]);

function unicodeNamePriority(platformID: number, languageID: number): number {
  if (platformID === 3 && languageID === 0x0409) return 0;
  if (platformID === 0) return 1;
  return 2;
}

function emptyUnicodeFontNames(nameTableError?: string): UnicodeFontNames {
  return {
    legacyFamilies: new Set(),
    legacyFamilyKeys: new Set(),
    preferredFamilies: new Set(),
    preferredFamilyKeys: new Set(),
    primaryLegacyFamily: undefined,
    eotNames: [],
    nameTableError,
  };
}

/**
 * Extracts all Unicode `Name ID 1` / `Name ID 16` family names and EOT UTF-16LE fields
 * from an SFNT `name` table in a single pass (`platformID === 0` or `platformID === 3`
 * with `encodingID === 1 || 10`, across all language IDs).
 */
function parseSfntUnicodeNames(
  bytes: Uint8Array,
  table: SfntTableRecord | undefined,
): UnicodeFontNames {
  if (table === undefined) {
    return emptyUnicodeFontNames("Font name table is missing");
  }
  if (table.length < 6) {
    return emptyUnicodeFontNames("Font name table is incomplete");
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const count = view.getUint16(table.offset + 2);
  const stringsOffset = view.getUint16(table.offset + 4);
  if (6 + count * 12 > table.length || stringsOffset > table.length) {
    return emptyUnicodeFontNames("Font name table record out of bounds");
  }

  const legacyFamilies = new Set<string>();
  const legacyFamilyKeys = new Set<string>();
  const preferredFamilies = new Set<string>();
  const preferredFamilyKeys = new Set<string>();
  let primaryLegacyFamily: string | undefined;
  let primaryLegacyPriority = Number.POSITIVE_INFINITY;
  const eotNames: UnicodeFontNames["eotNames"][number][] = [];
  let nameTableError: string | undefined;

  for (let index = 0; index < count; index += 1) {
    const record = table.offset + 6 + index * 12;
    const platformID = view.getUint16(record);
    const encodingID = view.getUint16(record + 2);
    const languageID = view.getUint16(record + 4);
    const nameID = view.getUint16(record + 6);
    const length = view.getUint16(record + 8);
    const offset = stringsOffset + view.getUint16(record + 10);
    if (offset > table.length || length > table.length - offset) {
      nameTableError ??= "Font name string out of bounds";
      continue;
    }
    const locale = unicodeNameLocale(platformID, encodingID, languageID);
    if (locale === undefined) continue;

    const raw = bytes.subarray(
      table.offset + offset,
      table.offset + offset + length,
    );
    if (raw.byteLength % 2 !== 0) {
      nameTableError ??= "Font name string is not UTF-16 encoded";
      continue;
    }

    if (nameID !== 16 && !eotRequiredNameIds.has(nameID)) continue;
    const priority = unicodeNamePriority(platformID, languageID);
    const decoded = utf16BeDecoder.decode(raw);
    if (eotRequiredNameIds.has(nameID) && decoded.trim() !== "") {
      eotNames.push({
        id: nameID,
        text: decoded,
        locale,
        encodingID,
        priority,
      });
    }

    if (nameID !== 1 && nameID !== 16) continue;
    if (decoded.trim() === "") continue;
    if (nameID === 1) {
      legacyFamilies.add(decoded);
      legacyFamilyKeys.add(fontFamilyKey(decoded));
      if (priority < primaryLegacyPriority) {
        primaryLegacyFamily = decoded;
        primaryLegacyPriority = priority;
      }
    } else {
      preferredFamilies.add(decoded);
      preferredFamilyKeys.add(fontFamilyKey(decoded));
    }
  }

  return {
    legacyFamilies,
    legacyFamilyKeys,
    preferredFamilies,
    preferredFamilyKeys,
    primaryLegacyFamily,
    eotNames: eotNames.sort((a, b) => a.priority - b.priority),
    nameTableError,
  };
}

/**
 * Fallback Unicode family extraction for WOFF/WOFF2 containers via `fontkit`'s
 * decompressed `name.records` across all language entries.
 */
function extractWoffUnicodeNames(font: fontkit.Font): UnicodeFontNames {
  const records = (font as unknown as FontkitExtras).name?.records;
  const legacyFamilies = new Set<string>();
  const legacyFamilyKeys = new Set<string>();
  const preferredFamilies = new Set<string>();
  const preferredFamilyKeys = new Set<string>();

  const fontFamilyRecords = records?.fontFamily ?? {};
  for (const value of Object.values(fontFamilyRecords)) {
    if (typeof value === "string" && value.trim() !== "") {
      legacyFamilies.add(value);
      legacyFamilyKeys.add(fontFamilyKey(value));
    }
  }

  const preferredFamilyRecords = records?.preferredFamily ?? {};
  for (const value of Object.values(preferredFamilyRecords)) {
    if (typeof value === "string" && value.trim() !== "") {
      preferredFamilies.add(value);
      preferredFamilyKeys.add(fontFamilyKey(value));
    }
  }

  const englishLegacy = fontFamilyRecords["en"];
  const firstLegacy = [...legacyFamilies][0];
  const fallbackFamily =
    typeof font.familyName === "string" && font.familyName.trim() !== ""
      ? font.familyName
      : undefined;
  const primaryLegacyFamily =
    typeof englishLegacy === "string" && englishLegacy.trim() !== ""
      ? englishLegacy
      : (firstLegacy ?? fallbackFamily);
  if (primaryLegacyFamily !== undefined && legacyFamilies.size === 0) {
    legacyFamilies.add(primaryLegacyFamily);
    legacyFamilyKeys.add(fontFamilyKey(primaryLegacyFamily));
  }

  return {
    legacyFamilies,
    legacyFamilyKeys,
    preferredFamilies,
    preferredFamilyKeys,
    primaryLegacyFamily,
    eotNames: [],
    nameTableError: undefined,
  };
}

function matchesAnyUnicodeFamily(
  parsed: ParsedFontBinary,
  family: string,
): boolean {
  const targetKey = fontFamilyKey(family);
  return (
    parsed.names.legacyFamilyKeys.has(targetKey) ||
    parsed.names.preferredFamilyKeys.has(targetKey)
  );
}

function matchesLegacyUnicodeFamily(
  parsed: ParsedFontBinary,
  family: string,
): boolean {
  return parsed.names.legacyFamilyKeys.has(fontFamilyKey(family));
}

function computeFontCategory(font: fontkit.Font): {
  readonly pitchFamily: number;
  readonly charset: number;
} {
  const panose = font["OS/2"]?.panose ?? [];
  const isFixedPitch =
    (font as unknown as FontkitExtras).post?.isFixedPitch ?? 0;
  return {
    pitchFamily: computePitchFamilyFromPanose(panose, isFixedPitch),
    charset: 0,
  };
}

function isValidWeightClass(value: unknown): value is number {
  return (
    typeof value === "number" &&
    Number.isInteger(value) &&
    value >= 1 &&
    value <= 1000
  );
}

type VariationAxis = {
  readonly min: number;
  readonly default: number;
  readonly max: number;
};

function readVariationAxes(
  bytes: Uint8Array,
  table: SfntTableRecord | undefined,
): ReadonlyMap<string, VariationAxis> {
  const axes = new Map<string, VariationAxis>();
  if (!table) return axes;
  const view = new DataView(
    bytes.buffer,
    bytes.byteOffset + table.offset,
    table.length,
  );
  const offset = view.getUint16(4);
  const count = view.getUint16(8);
  const stride = view.getUint16(10);
  if (
    view.getUint32(0) !== 0x10000 ||
    count === 0 ||
    stride < 20 ||
    offset < 16 ||
    offset + count * stride > table.length
  ) {
    throw new Error("Invalid OpenType fvar axis directory");
  }
  for (let i = 0; i < count; i++) {
    const record = offset + i * stride;
    const start = table.offset + record;
    const tag = String.fromCharCode(...bytes.subarray(start, start + 4));
    const min = view.getInt32(record + 4) / 65536;
    const defaultValue = view.getInt32(record + 8) / 65536;
    const max = view.getInt32(record + 12) / 65536;
    if (min > defaultValue || defaultValue > max || axes.has(tag))
      throw new Error(`Invalid OpenType fvar axis "${tag}"`);
    axes.set(tag, { min, default: defaultValue, max });
  }
  return axes;
}

function readFontkitVariationAxes(
  opened: fontkit.Font,
): ReadonlyMap<string, VariationAxis> {
  const axes = new Map<string, VariationAxis>();
  for (const [tag, axis] of Object.entries(opened.variationAxes ?? {})) {
    if (
      axis === undefined ||
      !Number.isFinite(axis.min) ||
      !Number.isFinite(axis.default) ||
      !Number.isFinite(axis.max) ||
      axis.min > axis.default ||
      axis.default > axis.max
    ) {
      return new Map();
    }
    axes.set(tag, {
      min: axis.min,
      default: axis.default,
      max: axis.max,
    });
  }
  return axes;
}

function unpackWoff1ToSfnt(bytes: Uint8Array): Uint8Array {
  if (bytes.byteLength < 44) {
    throw new Error("WOFF header is truncated");
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const flavor = String.fromCharCode(
    bytes[4]!,
    bytes[5]!,
    bytes[6]!,
    bytes[7]!,
  );
  if (flavor !== "\0\x01\0\0" && flavor !== "true" && flavor !== "OTTO") {
    throw new Error("WOFF does not wrap a single SFNT font");
  }
  const numTables = view.getUint16(12);
  if (44 + numTables * 20 > bytes.byteLength) {
    throw new Error("WOFF table directory is incomplete");
  }
  const tables = new Map<string, Uint8Array>();
  for (let index = 0; index < numTables; index += 1) {
    const rec = 44 + index * 20;
    const tag = String.fromCharCode(...bytes.subarray(rec, rec + 4));
    const offset = view.getUint32(rec + 4);
    const compLength = view.getUint32(rec + 8);
    const origLength = view.getUint32(rec + 12);
    if (offset > bytes.byteLength || compLength > bytes.byteLength - offset) {
      throw new Error(`WOFF table ${tag} exceeds file boundaries`);
    }
    const compressed = bytes.subarray(offset, offset + compLength);
    const raw = compLength < origLength ? unzlibSync(compressed) : compressed;
    if (raw.byteLength !== origLength) {
      throw new Error(`WOFF table ${tag} length mismatch`);
    }
    tables.set(tag, raw);
  }
  return packSfnt(flavor, tables);
}

function parseFontBinaryUncached(
  bytes: Uint8Array,
  identity: string,
): ParsedFontBinary {
  if (bytes.byteLength < 12) {
    throw new Error("Font data is empty or truncated");
  }
  const signature = String.fromCharCode(...bytes.subarray(0, 4));
  if (signature === "ttcf") {
    throw new Error("Font collections (TTC/OTC) are not supported");
  }
  const safeBytes = new Uint8Array(bytes);
  const sfnt = tryReadSfntDirectory(safeBytes);
  const opened = fontkit.create(safeBytes);
  if (
    !("unitsPerEm" in opened) ||
    typeof opened.hasGlyphForCodePoint !== "function"
  ) {
    throw new Error("Font collection is not a single font file");
  }

  let format: FontBinaryFormat;
  if (opened.type === "WOFF") {
    format = "WOFF";
  } else if (opened.type === "WOFF2") {
    format = "WOFF2";
  } else if (opened.type === "TTF") {
    if (sfnt === undefined) {
      throw new Error("SFNT header is invalid for uncompressed font");
    }
    const isCff =
      sfnt.signature === "OTTO" ||
      sfnt.tables.has("CFF ") ||
      sfnt.tables.has("CFF2");
    format = isCff ? "CFF" : "TTF";
  } else {
    throw new Error(
      `Unsupported font container type: ${String((opened as { readonly type?: unknown }).type)}`,
    );
  }

  const directoryTables = (opened as unknown as FontkitExtras).directory
    ?.tables;
  const hasTable = (tag: string): boolean =>
    Boolean(sfnt?.tables.has(tag)) ||
    (directoryTables !== undefined && tag in directoryTables) ||
    tag in opened;
  // Outline presence must inspect the font table directory rather than `tag in opened`,
  // because fontkit prototype getters can match absent SFNT tables on bitmap-only fonts.
  const hasOutlineDirectoryTable = (tag: string): boolean =>
    sfnt !== undefined
      ? sfnt.tables.has(tag)
      : directoryTables !== undefined
        ? tag in directoryTables
        : false;

  const hasFvar =
    hasTable("fvar") ||
    (opened.variationAxes !== undefined &&
      Object.keys(opened.variationAxes).length > 0);
  const hasGlyf =
    (format === "TTF"
      ? Boolean(sfnt?.tables.has("glyf"))
      : (format === "WOFF" || format === "WOFF2") &&
        hasOutlineDirectoryTable("glyf")) &&
    !hasOutlineDirectoryTable("CFF ") &&
    !hasOutlineDirectoryTable("CFF2");
  const hasVectorOutlines =
    hasGlyf ||
    hasOutlineDirectoryTable("CFF ") ||
    hasOutlineDirectoryTable("CFF2");
  const hasColorOrBitmapTable = hasUnsupportedColorOrBitmapTables(
    hasTable,
    hasVectorOutlines,
  );

  const os2 = opened["OS/2"];
  const hasOs2 = os2 !== undefined;
  let weightClass: number | undefined;
  let fsType: number | undefined;
  const rawOs2 = sfnt?.tables.get("OS/2");
  if (rawOs2 !== undefined && rawOs2.length >= 10) {
    const view = new DataView(
      safeBytes.buffer,
      safeBytes.byteOffset,
      safeBytes.byteLength,
    );
    const rawWeight = view.getUint16(rawOs2.offset + 4);
    weightClass = isValidWeightClass(rawWeight) ? rawWeight : undefined;
    fsType = view.getUint16(rawOs2.offset + 8);
  } else if (hasOs2 && isValidWeightClass(os2.usWeightClass)) {
    weightClass = os2.usWeightClass;
  }

  const isItalic = isItalicFontkit(opened);
  const os2Bold = Boolean(os2?.fsSelection?.bold);
  const { pitchFamily, charset } = computeFontCategory(opened);
  const panose =
    rawOs2 !== undefined && rawOs2.length >= 42
      ? formatPanoseHex(
          safeBytes.subarray(rawOs2.offset + 32, rawOs2.offset + 42),
        )
      : Array.isArray(os2?.panose) && os2.panose.length === 10
        ? formatPanoseHex(os2.panose)
        : undefined;
  const names =
    sfnt !== undefined
      ? parseSfntUnicodeNames(safeBytes, sfnt.tables.get("name"))
      : extractWoffUnicodeNames(opened);

  return {
    identity,
    bytes: safeBytes,
    format,
    font: opened,
    sfnt,
    names,
    hasGlyf,
    hasFvar,
    axes:
      sfnt !== undefined
        ? readVariationAxes(safeBytes, sfnt.tables.get("fvar"))
        : hasFvar
          ? readFontkitVariationAxes(opened)
          : new Map(),
    hasColorOrBitmapTable,
    hasOs2,
    weightClass,
    style: isItalic ? "italic" : "normal",
    os2Bold,
    isItalic,
    fsType,
    unitsPerEm: opened.unitsPerEm,
    ascent: opened.ascent,
    descent: opened.descent,
    lineGap: opened.lineGap,
    underlineThickness: opened.underlineThickness,
    underlinePosition: opened.underlinePosition,
    yStrikeoutSize: os2?.yStrikeoutSize ?? 0,
    yStrikeoutPosition: os2?.yStrikeoutPosition ?? 0,
    ...(panose === undefined ? {} : { panose }),
    pitchFamily,
    charset,
    hbEntry: undefined,
  };
}

function getOrParseFontBinary(
  bytes: Uint8Array,
  knownIdentity?: string,
): ParsedFontBinary {
  const identity = knownIdentity ?? bytesSha256(bytes);
  let parsed = parsedFontCache.get(identity);
  if (parsed === undefined) {
    parsed = parseFontBinaryUncached(bytes, identity);
    parsedFontCache.set(identity, parsed);
  }
  return parsed;
}

function tryGetOrParseFontBinary(
  bytes: Uint8Array,
  knownIdentity?: string,
): ParsedFontBinary | undefined {
  try {
    return getOrParseFontBinary(bytes, knownIdentity);
  } catch {
    return undefined;
  }
}

function ensureHarfBuzzFont(parsed: ParsedFontBinary): hb.Font | undefined {
  if (parsed.format !== "TTF" && parsed.format !== "CFF") {
    return undefined;
  }
  if (parsed.hbEntry === undefined) {
    const blob = new hb.Blob(parsed.bytes);
    const face = new hb.Face(blob, 0);
    const font = new hb.Font(face);
    font.setScale(parsed.unitsPerEm, parsed.unitsPerEm);
    parsed.hbEntry = { blob, face, font };
  }
  return parsed.hbEntry.font;
}

function toMeasureFace(parsed: ParsedFontBinary): FontMeasureFace {
  const face: FontMeasureFace = {
    identity: parsed.identity,
    unitsPerEm: parsed.unitsPerEm,
    ascent: parsed.ascent,
    descent: parsed.descent,
    lineGap: parsed.lineGap,
    underlineThickness: parsed.underlineThickness,
    underlinePosition: parsed.underlinePosition,
    yStrikeoutSize: parsed.yStrikeoutSize,
    yStrikeoutPosition: parsed.yStrikeoutPosition,
    os2Bold: parsed.os2Bold,
    hasColorOrBitmapTable: parsed.hasColorOrBitmapTable,
  };
  measureFaceCache.set(face, parsed);
  return face;
}

function parsedOfMeasureFace(face: FontMeasureFace): ParsedFontBinary {
  const cached =
    measureFaceCache.get(face) ?? parsedFontCache.get(face.identity);
  if (cached === undefined) {
    throw new Error(`Missing parsed font binary for ${face.identity}`);
  }
  return cached;
}

function fontErrorDetails(
  source: FontEmbeddingContext,
  extra?: Readonly<Record<string, unknown>>,
): Readonly<Record<string, unknown>> {
  return {
    font: {
      family: source.family,
      weight: source.weight,
      style: source.style,
    },
    ...extra,
  };
}

function failFont(
  source: FontEmbeddingContext,
  code: string,
  message: string,
  extra?: Readonly<Record<string, unknown>>,
): never {
  throw new CapabilityError(
    code,
    message,
    source.path,
    fontErrorDetails(source, extra),
  );
}

/**
 * Attempts to read static single-font weight (`OS/2.usWeightClass`) and glyph style
 * (`italic || oblique || italicAngle !== 0`) for `font()` construction.
 * Leaves variable coordinates unspecified for matching at resolve time. Corrupt or unsupported
 * resources are also deferred so diagnostics can identify the requesting node.
 */
export function tryInferStaticFontFaceMetadata(
  bytes: Uint8Array,
  knownIdentity?: string,
):
  | {
      readonly weight: number;
      readonly style: FontFaceStyle;
      readonly panose?: string | undefined;
      readonly pitchFamily: number;
    }
  | undefined {
  const parsed = tryGetOrParseFontBinary(bytes, knownIdentity);
  if (
    parsed === undefined ||
    parsed.hasFvar ||
    parsed.weightClass === undefined
  ) {
    return undefined;
  }
  return {
    weight: parsed.weightClass,
    style: parsed.style,
    ...(parsed.panose === undefined ? {} : { panose: parsed.panose }),
    pitchFamily: parsed.pitchFamily,
  };
}

/**
 * Inspects font binary candidate metadata, using `fontkit` for WOFF/WOFF2 containers
 * and delegating uncompressed SFNT buffers to pure-JS `DataView` parsing.
 */
export const inspectFontCandidate: FontCandidateInspector = (
  bytes,
  knownIdentity,
): InspectedFontCandidate => {
  if (bytes.byteLength < 12) return { kind: "unsupported" };
  const signature = String.fromCharCode(
    bytes[0]!,
    bytes[1]!,
    bytes[2]!,
    bytes[3]!,
  );
  if (signature !== "wOFF" && signature !== "wOF2") {
    return inspectFontCandidateBytes(bytes);
  }
  const parsed = tryGetOrParseFontBinary(bytes, knownIdentity);
  if (parsed === undefined) {
    return { kind: "unsupported" };
  }
  const classification = {
    ...(parsed.panose === undefined ? {} : { panose: parsed.panose }),
    pitchFamily: parsed.pitchFamily,
  };
  if (parsed.hasFvar) {
    if (!isSupportedVariableFont(parsed)) {
      return { kind: "unsupported" };
    }
    const wght = parsed.axes.get("wght");
    const ital = parsed.axes.get("ital");
    const slnt = parsed.axes.get("slnt");
    return {
      kind: "variable",
      weightClass: parsed.weightClass,
      style: parsed.style,
      ...(wght === undefined ? {} : { wght: { min: wght.min, max: wght.max } }),
      hasItal: ital !== undefined && ital.max >= 1 && ital.min <= 0,
      hasSlntNegative: slnt !== undefined && slnt.min < 0 && slnt.max >= 0,
      ...classification,
    };
  }
  if (parsed.weightClass === undefined) {
    return { kind: "unsupported" };
  }
  return {
    kind: "static",
    weightClass: parsed.weightClass,
    style: parsed.style,
    ...classification,
  };
};

function isSupportedVariableFont(parsed: ParsedFontBinary): boolean {
  return (
    parsed.hasFvar &&
    parsed.hasGlyf &&
    parsed.format !== "WOFF2" &&
    !parsed.hasColorOrBitmapTable &&
    parsed.axes.size > 0
  );
}

function supportsFontWeight(parsed: ParsedFontBinary, weight: number): boolean {
  const axis = parsed.axes.get("wght");
  return axis
    ? axis.min <= weight && weight <= axis.max
    : weight === parsed.weightClass;
}

function variableStyleCoordinates(
  parsed: ParsedFontBinary,
  style: FontFaceStyle,
): ReadonlyMap<string, number> | undefined {
  const coordinates = new Map<string, number>();
  const ital = parsed.axes.get("ital");
  const slnt = parsed.axes.get("slnt");
  if (ital && ital.max >= 1)
    coordinates.set("ital", style === "italic" ? 1 : 0);
  if (slnt && slnt.min < 0)
    coordinates.set("slnt", style === "italic" ? slnt.min : 0);
  if (!coordinates.size && style !== parsed.style) return undefined;
  for (const [tag, coordinate] of coordinates) {
    const axis = parsed.axes.get(tag)!;
    if (coordinate < axis.min || coordinate > axis.max) return undefined;
  }
  return coordinates;
}

function supportsFontStyle(
  parsed: ParsedFontBinary,
  style: FontFaceStyle,
): boolean {
  return variableStyleCoordinates(parsed, style) !== undefined;
}

type FaceResource = {
  readonly bytes: Uint8Array;
  readonly sha256: string;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
};
type AxisMismatch = "font-weight-mismatch" | "font-style-mismatch";

function failAxisMismatch(
  request: FontEmbeddingContext,
  code: AxisMismatch,
  field: string,
): never {
  const coordinate =
    code === "font-weight-mismatch"
      ? `weight ${request.weight}`
      : `style "${request.style}"`;
  return failFont(
    request,
    code,
    `Variable font "${request.family}" cannot provide ${coordinate}`,
    { field },
  );
}

type DeclaredFontSource = {
  resource: FaceResource;
  parsed: ParsedFontBinary | undefined;
};

function selectDeclaredFontSources(
  faces: readonly FontFace[],
  request: FontEmbeddingContext,
  purpose: "use" | "metadata",
): DeclaredFontSource[] {
  const matches: DeclaredFontSource[] = [];
  const outsideRange: DeclaredFontSource[] = [];
  let mismatch: AxisMismatch | undefined;
  for (const [index, face] of faces.entries()) {
    const resource = peekFontFaceResource(face);
    if (!resource) continue;
    const parsed = tryGetOrParseFontBinary(resource.bytes, resource.sha256);
    if (parsed && isSupportedVariableFont(parsed)) {
      if (
        purpose === "use" &&
        face.weight !== undefined &&
        !supportsFontWeight(parsed, face.weight)
      ) {
        failAxisMismatch(
          { ...request, weight: face.weight },
          "font-weight-mismatch",
          `faces.${index}.weight`,
        );
      }
      if (
        purpose === "use" &&
        face.style !== undefined &&
        !supportsFontStyle(parsed, face.style)
      ) {
        failAxisMismatch(
          { ...request, style: face.style },
          "font-style-mismatch",
          `faces.${index}.style`,
        );
      }
      if (
        (face.weight !== undefined && face.weight !== request.weight) ||
        (face.style !== undefined && face.style !== request.style)
      )
        continue;
      if (!supportsFontStyle(parsed, request.style)) {
        mismatch ??= "font-style-mismatch";
      } else if (!supportsFontWeight(parsed, request.weight)) {
        mismatch = "font-weight-mismatch";
      } else {
        matches.push({ resource, parsed });
        continue;
      }
      outsideRange.push({ resource, parsed });
    } else {
      // A corrupt or unsupported variable source must reach validation, even when its slot was omitted.
      const inferredWeight =
        parsed && !parsed.hasFvar
          ? (parsed.weightClass ?? 400)
          : request.weight;
      const inferredStyle =
        parsed && !parsed.hasFvar ? parsed.style : request.style;
      if (
        (face.weight ?? inferredWeight) === request.weight &&
        (face.style ?? inferredStyle) === request.style
      ) {
        matches.push({ resource, parsed });
      }
    }
  }
  if (!matches.length && mismatch) {
    // A script candidate can lack the glyph even when it cannot provide the requested coordinates.
    if (purpose === "metadata") return outsideRange;
    failAxisMismatch(
      request,
      mismatch,
      mismatch === "font-weight-mismatch"
        ? "style.fontWeight"
        : "style.fontStyle",
    );
  }
  return matches;
}

function sourceBold(
  parsed: ParsedFontBinary | undefined,
  request: FontEmbeddingContext,
): boolean {
  // Static fonts supply the native family style link. Variable instances use the requested RIBBI slot.
  return parsed &&
    !parsed.hasFvar &&
    parsed.weightClass === request.weight &&
    parsed.style === request.style
    ? parsed.os2Bold
    : request.weight >= 600;
}

/** Returns `true` when `font` declares at least one supported variable TrueType face requiring WASM instantiation. */
export function hasVariableFontFace(font: Font | string | undefined): boolean {
  if (typeof font !== "object" || font.faces === undefined) return false;
  for (const face of font.faces) {
    const resource = peekFontFaceResource(face);
    if (resource === undefined) continue;
    const parsed = tryGetOrParseFontBinary(resource.bytes, resource.sha256);
    if (parsed !== undefined && isSupportedVariableFont(parsed)) {
      return true;
    }
  }
  return false;
}

/** Materializes variable faces only after script selection identifies the referenced font. */
export function matchingDeclaredFontResources(
  faces: readonly FontFace[],
  request: FontEmbeddingContext,
): (FaceResource & {
  readonly bold: boolean;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
})[] {
  return selectDeclaredFontSources(faces, request, "use").map(
    ({ resource, parsed }) => ({
      ...(parsed && isSupportedVariableFont(parsed)
        ? staticFontResource(parsed, request)
        : resource),
      bold: sourceBold(parsed, request),
      ...(resource.substitute === undefined
        ? {}
        : { substitute: resource.substitute }),
      ...(resource.embeddable === undefined
        ? {}
        : { embeddable: resource.embeddable }),
    }),
  );
}

/** DrawingML has one bold flag per run, including runs whose Latin slot supplies no glyphs. */
export function declaredFontBold(
  faces: readonly FontFace[],
  request: FontEmbeddingContext,
): boolean {
  return sourceBold(
    selectDeclaredFontSources(faces, request, "metadata")[0]?.parsed,
    request,
  );
}

/** Script selection inspects the source cmap before deciding which font to use. */
export function declaredFontCoverage(
  faces: readonly FontFace[],
  request: FontEmbeddingContext,
): ((cp: number) => boolean) | undefined {
  const fonts: fontkit.Font[] = [];
  for (const { parsed } of selectDeclaredFontSources(
    faces,
    request,
    "metadata",
  )) {
    if (
      !parsed ||
      (parsed.hasFvar
        ? !isSupportedVariableFont(parsed)
        : parsed.weightClass !== request.weight ||
          parsed.style !== request.style)
    )
      return undefined;
    fonts.push(parsed.font);
  }
  if (!fonts.length) return undefined;
  return (cp) => fonts.some((font) => hasMappedGlyph(font, cp));
}

/** Materializes only the requested instance. All remaining axes use the font's default coordinates. */
function staticFontResource(
  parsed: ParsedFontBinary,
  request: FontEmbeddingContext,
): FaceResource {
  const key = `${parsed.identity}/${request.weight}/${request.style}`;
  const cached = staticInstances.get(key);
  if (cached !== undefined) return cached;
  const coordinates = new Map<string, number>();
  const style = variableStyleCoordinates(parsed, request.style)!;
  for (const [tag, axis] of parsed.axes) {
    coordinates.set(
      tag,
      tag === "wght" ? request.weight : (style.get(tag) ?? axis.default),
    );
  }
  try {
    const sourceSfntBytes =
      parsed.sfnt !== undefined
        ? parsed.bytes
        : parsed.format === "WOFF"
          ? unpackWoff1ToSfnt(parsed.bytes)
          : (() => {
              throw new Error("Variable font container is not SFNT or WOFF");
            })();
    const sourceSfnt = parsed.sfnt ?? readSfntDirectory(sourceSfntBytes);
    const pinned = instantiateFont(sourceSfntBytes, coordinates);
    const directory = readSfntDirectory(pinned);
    if (
      directory.tables.has("fvar") ||
      directory.tables.has("gvar") ||
      !directory.tables.has("glyf")
    ) {
      throw new Error("HarfBuzz did not produce a static TrueType instance");
    }
    const tables = sfntTableBytes(directory.tables, pinned);
    const os2 = tables.get("OS/2")!;
    const head = tables.get("head")!;
    const os2View = new DataView(os2.buffer, os2.byteOffset, os2.byteLength);
    const headView = new DataView(
      head.buffer,
      head.byteOffset,
      head.byteLength,
    );
    const bold = request.weight >= 600;
    const italic = request.style === "italic";
    const selection =
      (bold ? 0x20 : 0) | (italic ? 1 : 0) | (!bold && !italic ? 0x40 : 0);
    os2View.setUint16(4, request.weight);
    // Also clear OBLIQUE: Office uses ITALIC for the two italic slots.
    os2View.setUint16(62, (os2View.getUint16(62) & ~0x261) | selection);
    headView.setUint16(
      44,
      (headView.getUint16(44) & ~3) | (bold ? 1 : 0) | (italic ? 2 : 0),
    );
    const post = tables.get("post");
    if (!italic && post && post.length >= 8) {
      // A variable font may have an italic default. A pinned upright face must also read as upright through post.
      new DataView(post.buffer, post.byteOffset, post.byteLength).setInt32(
        4,
        0,
      );
    }
    const subfamily = bold
      ? italic
        ? "Bold Italic"
        : "Bold"
      : italic
        ? "Italic"
        : "Regular";
    const originalNames = sourceSfnt.tables.get("name")!;
    tables.set(
      "name",
      instanceNames(
        sourceSfntBytes.subarray(
          originalNames.offset,
          originalNames.offset + originalNames.length,
        ),
        subfamily,
        parsed.names.primaryLegacyFamily,
      ),
    );
    const bytes = packSfnt(directory.signature, tables);
    const instance = { bytes, sha256: bytesSha256(bytes) };
    staticInstances.set(key, instance);
    return instance;
  } catch (error) {
    return failFont(
      request,
      "unsupported-font-format",
      `Cannot instantiate variable font "${request.family}": ${error instanceof Error ? error.message : String(error)}`,
    );
  }
}

/**
 * Validates that a font face resource is a single non-variable font whose actual `OS/2`
 * weight and italic metadata match the declared `weight` and `style`.
 */
export function validateFontFaceResource(
  source: FontResourceDescriptor,
): FontMeasureFace {
  let parsed: ParsedFontBinary;
  try {
    parsed = getOrParseFontBinary(source.data, source.identity);
  } catch (error) {
    return failFont(
      source,
      "unsupported-font-format",
      `Cannot parse font file for ${source.family}: ${error instanceof Error ? error.message : String(error)}`,
    );
  }
  if (parsed.hasFvar) {
    return failFont(
      source,
      "unsupported-font-format",
      `Variable font "${source.family}" requires monochrome TrueType outlines`,
    );
  }
  if (parsed.weightClass === undefined) {
    return failFont(
      source,
      "unsupported-font-format",
      `Font file for ${source.family} is missing a valid OS/2 usWeightClass (1..1000)`,
    );
  }
  if (parsed.weightClass !== source.weight) {
    return failFont(
      source,
      "font-weight-mismatch",
      `Font value for ${source.family} declared weight ${source.weight}, but file OS/2 usWeightClass is ${parsed.weightClass}`,
    );
  }
  if (parsed.style !== source.style) {
    return failFont(
      source,
      "font-style-mismatch",
      `Font value for ${source.family} declared style "${source.style}", but file metadata indicates "${parsed.style}"`,
    );
  }
  return toMeasureFace(parsed);
}

/**
 * Opens a validated font face for text measurement and preview outline extraction,
 * verifying family match (unless `substitute` is true), line metrics, and initializing
 * HarfBuzz shaping for static `.ttf` and static CFF `.otf` fonts.
 */
export function openMeasureFontFace(
  source: FontResourceDescriptor,
): FontMeasureFace {
  const face = validateFontFaceResource(source);
  const parsed = parsedOfMeasureFace(face);
  if (!source.substitute && !matchesAnyUnicodeFamily(parsed, source.family)) {
    const declaredFamily =
      parsed.names.primaryLegacyFamily ??
      [...parsed.names.preferredFamilies][0] ??
      parsed.font.familyName;
    return failFont(
      source,
      "font-substitution-required",
      `Metrics file declares ${declaredFamily}; retaining output font name ${source.family} requires setting Font.substitute explicitly`,
      { reason: "font-substitution-required" },
    );
  }
  if (
    !Number.isFinite(parsed.unitsPerEm) ||
    parsed.unitsPerEm <= 0 ||
    !Number.isFinite(parsed.ascent) ||
    !Number.isFinite(parsed.descent) ||
    !Number.isFinite(parsed.lineGap)
  ) {
    return failFont(
      source,
      "font-metrics-invalid",
      `Font line metrics for ${source.family} are invalid`,
      { reason: "font-metrics-invalid" },
    );
  }
  ensureHarfBuzzFont(parsed);
  return face;
}

/** Returns unique visible characters in `text` that lack a non-.notdef glyph in `face`. */
export function findMissingFontGlyphs(
  face: FontMeasureFace,
  text: string,
  requiresVisibleGlyph: (character: string) => boolean,
): string[] {
  const parsed = parsedOfMeasureFace(face);
  const missing = new Set<string>();
  for (const character of text) {
    if (!requiresVisibleGlyph(character)) continue;
    const codePoint = character.codePointAt(0);
    if (codePoint !== undefined && !hasMappedGlyph(parsed.font, codePoint)) {
      missing.add(character);
    }
  }
  return [...missing];
}

/** Shapes `visibleText` and returns per-glyph horizontal advances in font design units. */
export function shapeFontAdvances(
  face: FontMeasureFace,
  visibleText: string,
): readonly number[] {
  if (visibleText === "") return [];
  const parsed = parsedOfMeasureFace(face);
  const hbFont = ensureHarfBuzzFont(parsed);
  if (hbFont !== undefined) {
    return withHbBuffer((buffer) => {
      buffer.addText(visibleText);
      buffer.guessSegmentProperties();
      hb.shape(hbFont, buffer);
      return buffer
        .getGlyphInfosAndPositions()
        .map((item) => item.xAdvance ?? 0);
    });
  }
  const shaped = parsed.font.layout(visibleText);
  return shaped.positions.map((position) => position.xAdvance);
}

/** Returns unkerned `hmtx` horizontal advances in font design units per code point. */
export function unkernedFontAdvances(
  face: FontMeasureFace,
  visibleText: string,
): readonly number[] {
  if (visibleText === "") return [];
  const parsed = parsedOfMeasureFace(face);
  const cache = (parsed.unkernedAdvanceCache ??= new Map<number, number>());
  const advances: number[] = [];
  for (const ch of visibleText) {
    const cp = ch.codePointAt(0);
    if (cp === undefined) continue;
    let width = cache.get(cp);
    if (width === undefined) {
      const glyph = parsed.font.glyphForCodePoint(cp) as
        | { readonly advanceWidth: number }
        | null
        | undefined;
      if (glyph != null) {
        width = glyph.advanceWidth;
      } else {
        const hbFont = ensureHarfBuzzFont(parsed);
        width =
          hbFont === undefined
            ? 0
            : withHbBuffer((buffer) => {
                buffer.addText(ch);
                buffer.guessSegmentProperties();
                hb.shape(hbFont, buffer);
                return buffer.getGlyphInfosAndPositions()[0]?.xAdvance ?? 0;
              });
      }
      cache.set(cp, width);
    }
    advances.push(width);
  }
  return advances;
}

/** Shapes `visibleText` with direction/language and returns SVG glyph outline paths and offsets. */
export function shapeFontOutlines(
  face: FontMeasureFace,
  visibleText: string,
  isRtl: boolean,
  lang: string | undefined,
): readonly ShapedOutlineGlyph[] {
  if (visibleText === "") return [];
  const parsed = parsedOfMeasureFace(face);
  const hbFont = ensureHarfBuzzFont(parsed);
  if (hbFont !== undefined) {
    return withHbBuffer((buffer) => {
      buffer.addText(visibleText);
      buffer.guessSegmentProperties();
      buffer.setDirection(isRtl ? hb.Direction.RTL : hb.Direction.LTR);
      if (lang !== undefined) {
        buffer.setLanguage(lang);
      }
      hb.shape(hbFont, buffer);
      return buffer.getGlyphInfosAndPositions().map((item) => ({
        path: hbFont.glyphToPath(item.codepoint),
        xAdvance: item.xAdvance ?? 0,
        xOffset: item.xOffset ?? 0,
        yOffset: item.yOffset ?? 0,
        cluster: item.cluster,
        isSpace: /\p{White_Space}/u.test(visibleText[item.cluster] ?? ""),
      }));
    });
  }
  const fkRun = parsed.font.layout(
    visibleText,
    undefined,
    undefined,
    undefined,
    isRtl ? "rtl" : "ltr",
  );
  return fkRun.glyphs.map((glyph, index) => {
    const pos = fkRun.positions[index]!;
    const isSpace = glyph.codePoints.some((cp) =>
      /\p{White_Space}/u.test(String.fromCodePoint(cp)),
    );
    return {
      path: glyph.path.toSVG(),
      xAdvance: pos.xAdvance,
      xOffset: pos.xOffset,
      yOffset: pos.yOffset,
      cluster: index,
      isSpace,
    };
  });
}

function checkFsTypeEmbeddability(fsType: number): boolean {
  const usagePermission = fsType & 0x000f;
  if (![0, 2, 4, 8].includes(usagePermission) || (fsType & ~0x030f) !== 0) {
    return false;
  }
  if (
    usagePermission === 2 ||
    usagePermission === 4 ||
    (fsType & 0x0200) !== 0
  ) {
    return false;
  }
  return true;
}

/**
 * Checks whether raw font bytes, declared `family` (`Name ID 1`), and author policy allow full
 * TrueType font embedding.
 */
export function isTrueTypeFontEmbeddable(
  bytes: Uint8Array,
  family: string,
  substitute: boolean,
  declaredEmbeddable: boolean,
  knownIdentity?: string,
): boolean {
  if (substitute || !declaredEmbeddable) return false;
  const parsed = tryGetOrParseFontBinary(bytes, knownIdentity);
  if (
    parsed === undefined ||
    !parsed.hasGlyf ||
    parsed.hasFvar ||
    parsed.hasColorOrBitmapTable ||
    parsed.sfnt === undefined ||
    !parsed.sfnt.tables.has("head") ||
    !parsed.sfnt.tables.has("name") ||
    parsed.fsType === undefined
  ) {
    return false;
  }
  if (!matchesLegacyUnicodeFamily(parsed, family)) {
    return false;
  }
  const os2 = parsed.sfnt.tables.get("OS/2");
  if (os2 === undefined || os2.length < 64) {
    return false;
  }
  return checkFsTypeEmbeddability(parsed.fsType);
}

/** Validates that a font face satisfies OOXML static TrueType EOT embedding requirements. */
export function validateEmbeddableTrueTypeFont(
  input: FontEmbeddingContext & {
    readonly identity: string;
    readonly bytes?: Uint8Array;
    readonly substitute: boolean;
    readonly embeddable: boolean;
    readonly bold: boolean;
    readonly italic: boolean;
  },
  mode: FontEmbeddingMode,
): CheckedEmbeddableTrueType {
  if (!input.embeddable) {
    return failFont(
      input,
      "font-not-embeddable",
      `${input.family} explicitly declares embeddable: false and cannot satisfy font embedding request`,
    );
  }
  if (input.substitute) {
    const parsed =
      input.bytes !== undefined
        ? tryGetOrParseFontBinary(input.bytes, input.identity)
        : undefined;
    const nativeLegacy = parsed?.names.primaryLegacyFamily;
    if (
      parsed !== undefined &&
      matchesLegacyUnicodeFamily(parsed, input.family)
    ) {
      const nativeName = nativeLegacy ?? input.family;
      return failFont(
        input,
        "font-substitute-not-embeddable",
        `Font "${input.family}" sets substitute: true, but the font file's native Name ID 1 ("${nativeName}") already matches "${input.family}"; remove redundant substitute: true to enable embedding.`,
      );
    }
    if (nativeLegacy !== undefined) {
      return failFont(
        input,
        "font-substitute-not-embeddable",
        `Font "${input.family}" sets substitute: true with a font file whose native Name ID 1 is "${nativeLegacy}"; substitute fonts cannot be embedded under another family name.`,
      );
    }
    return failFont(
      input,
      "font-substitute-not-embeddable",
      `Font "${input.family}" uses substitute font metrics and cannot satisfy embedding request for the declared family`,
    );
  }
  if (input.bytes === undefined || input.identity === "missing") {
    return failFont(
      input,
      "font-embedding-resource-missing",
      `${input.family} ${input.weight} ${input.style} is missing an embeddable font resource; pass fonts or a FontProvider via options.fonts, or use @officedk/pptxdk/node in Node.js`,
    );
  }

  const actualIdentity = bytesSha256(input.bytes);
  if (actualIdentity !== input.identity) {
    return failFont(
      input,
      "invalid-font-face",
      `Font resource identity for ${input.family} does not match actual bytes`,
    );
  }

  let parsed: ParsedFontBinary;
  try {
    parsed = getOrParseFontBinary(input.bytes, actualIdentity);
  } catch (error) {
    return failFont(
      input,
      "unsupported-font-format",
      `Failed to parse TrueType font tables for ${input.family}: ${error instanceof Error ? error.message : String(error)}`,
    );
  }

  if (parsed.hasFvar) {
    return failFont(
      input,
      "unsupported-font-format",
      `Variable font "${input.family}" must be resolved to a static monochrome TrueType instance before embedding`,
    );
  }
  if (parsed.hasColorOrBitmapTable) {
    return failFont(
      input,
      "unsupported-font-format",
      `Font embedding only supports monochrome static TrueType outlines; color or bitmap font "${input.family}" is not supported`,
    );
  }
  if (
    parsed.format !== "TTF" ||
    !parsed.hasGlyf ||
    parsed.sfnt === undefined ||
    !parsed.sfnt.tables.has("OS/2") ||
    !parsed.sfnt.tables.has("head") ||
    !parsed.sfnt.tables.has("name")
  ) {
    return failFont(
      input,
      "unsupported-font-format",
      "Font embedding only supports static TrueType (glyf) outlines; CFF OpenType (.otf), WOFF, WOFF2, and font collections are not supported",
    );
  }

  const os2 = parsed.sfnt.tables.get("OS/2")!;
  if (
    os2.length < 64 ||
    parsed.fsType === undefined ||
    parsed.weightClass === undefined
  ) {
    return failFont(
      input,
      "unsupported-font-format",
      "Font OS/2 table is missing weight, fsType, or style selection fields",
    );
  }

  const fsType = parsed.fsType;
  const usagePermission = fsType & 0x000f;
  if (![0, 2, 4, 8].includes(usagePermission) || (fsType & ~0x030f) !== 0) {
    return failFont(
      input,
      "invalid-font-permissions",
      `OS/2 fsType of ${input.family} contains invalid or reserved permission flags`,
    );
  }
  if (usagePermission === 2) {
    return failFont(
      input,
      "font-embedding-restricted",
      `OS/2 fsType of ${input.family} restricts embedding`,
    );
  }
  if (usagePermission === 4) {
    return failFont(
      input,
      "font-embedding-preview-print",
      `OS/2 fsType of ${input.family} permits only preview and print, which cannot satisfy font embedding for editable presentations`,
    );
  }
  if (mode === "subset" && (fsType & 0x0100) !== 0) {
    return failFont(
      input,
      "font-subsetting-forbidden",
      `OS/2 fsType of ${input.family} forbids subsetting; switch to full embedding or omit embedding request`,
    );
  }
  if ((fsType & 0x0200) !== 0) {
    return failFont(
      input,
      "font-embedding-bitmap-only",
      `OS/2 fsType of ${input.family} allows bitmap embedding only and cannot embed TrueType outlines`,
    );
  }

  if (!matchesLegacyUnicodeFamily(parsed, input.family)) {
    const nativeLegacy = parsed.names.primaryLegacyFamily;
    if (parsed.names.preferredFamilyKeys.has(fontFamilyKey(input.family))) {
      const nativeLabel =
        nativeLegacy ?? "an unspecified Name ID 1 legacy family";
      return failFont(
        input,
        "font-family-mismatch",
        `Font "${input.family}" matches typographic Name ID 16 only, whereas embedding requires matching the font file's native Name ID 1 legacy family "${nativeLabel}". Register an independent font("${nativeLabel}", ...) for embedding, or disable embedFonts.`,
      );
    }
    const nativeLabel =
      nativeLegacy ??
      [...parsed.names.preferredFamilies][0] ??
      parsed.font.familyName ??
      "unknown";
    return failFont(
      input,
      "font-family-mismatch",
      `Font file's native Name ID 1 family "${nativeLabel}" does not match declared family "${input.family}". Register font("${nativeLabel}", ...) for embedding, or set substitute: true for unembedded measurement only.`,
    );
  }
  if (parsed.weightClass !== input.weight) {
    return failFont(
      input,
      "font-weight-mismatch",
      `${input.family} requested ${input.weight} weight, but OS/2 usWeightClass is ${parsed.weightClass}`,
    );
  }
  if (
    parsed.os2Bold !== input.bold ||
    parsed.isItalic !== input.italic ||
    parsed.isItalic !== (input.style === "italic")
  ) {
    return failFont(
      input,
      "font-style-mismatch",
      `OS/2 fsSelection of ${input.family} does not match bold or italic styles emitted for text`,
    );
  }

  return {
    identity: parsed.identity,
    primaryLegacyFamily: parsed.names.primaryLegacyFamily,
    weightClass: parsed.weightClass,
    fsType,
    os2Bold: parsed.os2Bold,
    isItalic: parsed.isItalic,
    ...(parsed.panose === undefined ? {} : { panose: parsed.panose }),
    pitchFamily: parsed.pitchFamily,
    charset: parsed.charset,
  };
}

function getEotNameUtf16Le(
  names: UnicodeFontNames,
  id: number,
  context: FontEmbeddingContext,
): Uint8Array {
  if (names.nameTableError !== undefined) {
    return failFont(context, "unsupported-font-format", names.nameTableError);
  }
  const family = names.eotNames.find(
    (record) =>
      record.id === 1 &&
      fontFamilyKey(record.text) === fontFamilyKey(context.family),
  );
  const candidates = names.eotNames.filter((record) => record.id === id);
  const localized = candidates.filter(
    (record) => record.locale === family?.locale,
  );
  // Two encodings in the same language can spell the family differently.
  const field =
    (id === 1
      ? family
      : localized.find((record) => record.encodingID === family?.encodingID)) ??
    localized[0] ??
    candidates[0];
  if (field === undefined) {
    return failFont(
      context,
      "unsupported-font-format",
      `Font name table is missing Unicode name field ${id} required for EOT`,
    );
  }
  const out = new Uint8Array(field.text.length * 2);
  for (let index = 0; index < field.text.length; index += 1) {
    const code = field.text.charCodeAt(index);
    out[index * 2] = code & 0xff;
    out[index * 2 + 1] = code >>> 8;
  }
  return out;
}

async function subsetTrueTypeAndVerify(
  parsed: ParsedFontBinary,
  checked: CheckedEmbeddableTrueType,
  characters: string,
  context: FontEmbeddingContext,
  requiresVisibleGlyph: (character: string) => boolean,
  signal?: AbortSignal,
): Promise<Uint8Array> {
  const requiredCharacters = [...new Set(characters)];
  const missingCharacters = requiredCharacters.filter((character) => {
    const codePoint = character.codePointAt(0);
    return (
      codePoint !== undefined &&
      requiresVisibleGlyph(character) &&
      !hasMappedGlyph(parsed.font, codePoint)
    );
  });
  if (missingCharacters.length > 0) {
    return failFont(
      context,
      "font-missing-glyph",
      `${context.family} ${context.weight} ${context.style} font is missing glyph for emitted character ${missingCharacters[0]!}`,
      { characters: missingCharacters },
    );
  }

  let subsetBytes: Uint8Array;
  try {
    // Coverage check ignores non-glyph codepoints, but the original character stream is passed to HarfBuzz to retain layout closure.
    subsetBytes = await subsetFont(parsed.bytes, characters, signal);
  } catch (error) {
    signal?.throwIfAborted();
    return failFont(
      context,
      "font-subsetting-failed",
      `Failed to generate character subset for ${context.family}: ${error instanceof Error ? error.message : String(error)}`,
    );
  }

  let subsetParsed: ParsedFontBinary;
  try {
    subsetParsed = parseFontBinaryUncached(
      subsetBytes,
      bytesSha256(subsetBytes),
    );
    if (
      subsetParsed.format !== "TTF" ||
      !subsetParsed.hasGlyf ||
      subsetParsed.hasFvar ||
      subsetParsed.sfnt === undefined ||
      !subsetParsed.sfnt.tables.has("OS/2") ||
      !subsetParsed.sfnt.tables.has("head") ||
      !subsetParsed.sfnt.tables.has("name")
    ) {
      throw new Error("Subset is not a static TrueType font");
    }
  } catch (error) {
    return failFont(
      context,
      "font-subsetting-failed",
      `Failed to parse character subset for ${context.family} independently: ${error instanceof Error ? error.message : String(error)}`,
    );
  }

  if (
    subsetParsed.weightClass !== checked.weightClass ||
    subsetParsed.font["OS/2"].fsType.editable !==
      parsed.font["OS/2"].fsType.editable ||
    subsetParsed.font["OS/2"].fsType.noSubsetting !==
      parsed.font["OS/2"].fsType.noSubsetting ||
    subsetParsed.os2Bold !== parsed.os2Bold ||
    subsetParsed.isItalic !== checked.isItalic
  ) {
    return failFont(
      context,
      "font-subsetting-failed",
      `Character subset for ${context.family} did not retain embedding permissions and styles of the original font`,
    );
  }
  for (const character of requiredCharacters) {
    const codePoint = character.codePointAt(0);
    if (
      codePoint !== undefined &&
      requiresVisibleGlyph(character) &&
      !subsetParsed.font.hasGlyphForCodePoint(codePoint)
    ) {
      return failFont(
        context,
        "font-subsetting-failed",
        `Character subset for ${context.family} did not retain emitted character ${character}`,
      );
    }
  }
  return subsetBytes;
}

function packUncompressedEot(
  parsed: ParsedFontBinary,
  checked: CheckedEmbeddableTrueType,
  payloadBytes: Uint8Array,
  context: FontEmbeddingContext,
): Uint8Array {
  const sourceBytes = parsed.bytes;
  const sourceSfnt = parsed.sfnt!;
  const os2 = sourceSfnt.tables.get("OS/2")!;
  const view = new DataView(
    sourceBytes.buffer,
    sourceBytes.byteOffset,
    sourceBytes.byteLength,
  );
  let payloadSfnt: SfntDirectory;
  try {
    payloadSfnt = readSfntDirectory(payloadBytes);
  } catch (error) {
    return failFont(
      context,
      "unsupported-font-format",
      error instanceof Error ? error.message : String(error),
    );
  }
  const payloadHead = payloadSfnt.tables.get("head");
  if (payloadHead === undefined) {
    return failFont(
      context,
      "unsupported-font-format",
      "Font payload is missing head table",
    );
  }
  const payloadView = new DataView(
    payloadBytes.buffer,
    payloadBytes.byteOffset,
    payloadBytes.byteLength,
  );
  const os2Version = view.getUint16(os2.offset);
  const field32 = (offset: number) =>
    offset + 4 <= os2.length ? view.getUint32(os2.offset + offset) : 0;
  const panose = sourceBytes.slice(os2.offset + 32, os2.offset + 42);
  const chunks: Uint8Array[] = [];
  const u8 = (value: number) => chunks.push(Uint8Array.of(value));
  const u16 = (value: number) => {
    const chunk = new Uint8Array(2);
    new DataView(chunk.buffer).setUint16(0, value, true);
    chunks.push(chunk);
  };
  const u32 = (value: number) => {
    const chunk = new Uint8Array(4);
    new DataView(chunk.buffer).setUint32(0, value >>> 0, true);
    chunks.push(chunk);
  };
  u32(0);
  u32(payloadBytes.byteLength);
  u32(0x00020002);
  u32(0);
  chunks.push(panose);
  u8(1);
  u8(checked.isItalic ? 1 : 0);
  u32(checked.weightClass);
  u16(checked.fsType);
  u16(0x504c);
  for (const offset of [42, 46, 50, 54]) u32(field32(offset));
  for (const offset of [78, 82]) {
    u32(os2Version >= 1 && os2.length >= offset + 4 ? field32(offset) : 0);
  }
  u32(payloadView.getUint32(payloadHead.offset + 8));
  for (let index = 0; index < 4; index += 1) u32(0);
  for (const id of [1, 2, 5, 4]) {
    const name = getEotNameUtf16Le(parsed.names, id, context);
    u16(0);
    u16(name.byteLength);
    chunks.push(name);
  }
  u16(0);
  u16(0);
  u32(0x50475342);
  u32(0);
  u16(0);
  u16(0);
  u32(0);
  u32(0);
  chunks.push(payloadBytes);
  const size = chunks.reduce((sum, chunk) => sum + chunk.byteLength, 0);
  const output = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) {
    output.set(chunk, offset);
    offset += chunk.byteLength;
  }
  new DataView(output.buffer).setUint32(0, size, true);
  return output;
}

/**
 * Generates an uncompressed EOT (`.fntdata`) container for an already-validated
 * static TrueType font in either `"full"` or `"subset"` embedding mode.
 */
export function buildEmbeddedEotPayload(
  sourceBytes: Uint8Array,
  checked: CheckedEmbeddableTrueType,
  mode: "full",
  characters: undefined,
  context: FontEmbeddingContext,
  requiresVisibleGlyph: (character: string) => boolean,
): Uint8Array;
export function buildEmbeddedEotPayload(
  sourceBytes: Uint8Array,
  checked: CheckedEmbeddableTrueType,
  mode: "subset",
  characters: string,
  context: FontEmbeddingContext,
  requiresVisibleGlyph: (character: string) => boolean,
  signal?: AbortSignal,
): Promise<Uint8Array>;
export function buildEmbeddedEotPayload(
  sourceBytes: Uint8Array,
  checked: CheckedEmbeddableTrueType,
  mode: FontEmbeddingMode,
  characters: string | undefined,
  context: FontEmbeddingContext,
  requiresVisibleGlyph: (character: string) => boolean,
  signal?: AbortSignal,
): Uint8Array | Promise<Uint8Array> {
  const parsed = getOrParseFontBinary(sourceBytes, checked.identity);
  if (parsed.sfnt === undefined) {
    return failFont(
      context,
      "unsupported-font-format",
      `Font data for ${context.family} is not a valid SFNT file`,
    );
  }
  if (mode === "full")
    return packUncompressedEot(parsed, checked, parsed.bytes, context);
  return subsetTrueTypeAndVerify(
    parsed,
    checked,
    characters ?? "",
    context,
    requiresVisibleGlyph,
    signal,
  ).then((bytes) => packUncompressedEot(parsed, checked, bytes, context));
}

/**
 * Inspects unpacked SFNT bytes from an imported PPTX embedded font part, returning
 * family match status and `1..1000` weight / unified italic metadata if valid TrueType.
 */
export function inspectImportedEmbeddedFont(
  ttfBytes: Uint8Array,
  declaredTypeface: string,
): ImportedEmbeddedFontInfo | undefined {
  const parsed = tryGetOrParseFontBinary(ttfBytes);
  if (parsed === undefined || parsed.format !== "TTF" || parsed.hasFvar) {
    return undefined;
  }
  return {
    familyMatches: matchesAnyUnicodeFamily(parsed, declaredTypeface),
    weight: parsed.weightClass,
    style: parsed.hasOs2 ? parsed.style : undefined,
  };
}

function sfntTableBytes(
  records: ReadonlyMap<string, SfntTableRecord>,
  bytes: Uint8Array,
): Map<string, Uint8Array> {
  const tables = new Map<string, Uint8Array>();
  for (const [tag, { offset, length }] of records) {
    tables.set(tag, bytes.subarray(offset, offset + length));
  }
  return tables;
}

export type UnpackedCollectionFace = {
  readonly bytes: Uint8Array;
  readonly weight?: number;
  readonly style?: FontFaceStyle;
  readonly panose?: string | undefined;
  readonly pitchFamily: number;
};

/**
 * Parses a TrueType/OpenType Collection (`ttcf` v1/v2) binary buffer and reconstructs standalone
 * SFNT faces for members matching `family` (or the sole family when `substitute: true`).
 */
export function unpackFontCollectionFaces(
  bytes: Uint8Array,
  family: string,
  options: { readonly substitute?: boolean | undefined } = {},
): readonly UnpackedCollectionFace[] {
  const failCollection = (code: string, message: string): never => {
    throw new CapabilityError(code, message, undefined, {
      font: { family },
    });
  };

  if (bytes.byteLength < 12) {
    return failCollection(
      "unsupported-font-format",
      "Font collection data is empty or truncated",
    );
  }
  const tag = String.fromCharCode(...bytes.subarray(0, 4));
  if (tag !== "ttcf") {
    return failCollection(
      "unsupported-font-format",
      "Font collection data must begin with a valid 'ttcf' header",
    );
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const majorVersion = view.getUint16(4);
  const minorVersion = view.getUint16(6);
  if ((majorVersion !== 1 && majorVersion !== 2) || minorVersion !== 0) {
    return failCollection(
      "unsupported-font-format",
      `Unsupported font collection version ${majorVersion}.${minorVersion}`,
    );
  }
  const numFonts = view.getUint32(8);
  if (numFonts === 0 || (bytes.byteLength - 12) / 4 < numFonts) {
    return failCollection(
      "unsupported-font-format",
      "Font collection header has invalid or truncated member offset table",
    );
  }

  const members: {
    readonly sfnt: SfntDirectory;
    readonly names: UnicodeFontNames;
    readonly allFamilyKeys: ReadonlySet<string>;
    readonly displayFamily: string | undefined;
  }[] = [];

  for (let index = 0; index < numFonts; index += 1) {
    const dirOffset = view.getUint32(12 + index * 4);
    let sfnt: SfntDirectory;
    try {
      sfnt = readSfntDirectoryAt(bytes, dirOffset);
    } catch (error) {
      return failCollection(
        "unsupported-font-format",
        `Corrupt member font at index ${index} in font collection: ${error instanceof Error ? error.message : String(error)}`,
      );
    }
    const names = parseSfntUnicodeNames(bytes, sfnt.tables.get("name"));
    const allFamilyKeys = new Set([
      ...names.legacyFamilyKeys,
      ...names.preferredFamilyKeys,
    ]);
    const displayFamily =
      names.primaryLegacyFamily ??
      [...names.preferredFamilies][0] ??
      [...names.legacyFamilies][0];
    members.push({ sfnt, names, allFamilyKeys, displayFamily });
  }

  const targetKey = fontFamilyKey(family);
  let matched = members.filter((member) => member.allFamilyKeys.has(targetKey));

  if (matched.length === 0 && options.substitute === true) {
    // Allow substitute aliases only when all collection members share one common family.
    const commonKeys = new Set(members[0]!.allFamilyKeys);
    for (let index = 1; index < members.length; index += 1) {
      for (const key of commonKeys) {
        if (!members[index]!.allFamilyKeys.has(key)) {
          commonKeys.delete(key);
        }
      }
    }
    if (commonKeys.size > 0) {
      matched = members;
    }
  }

  if (matched.length === 0) {
    const available = [
      ...new Set(
        members
          .map((m) => m.displayFamily)
          .filter((name): name is string => name !== undefined),
      ),
    ];
    const availablePart =
      available.length > 0
        ? `; available families: ${available.join(", ")}`
        : "";
    return failCollection(
      "font-family-mismatch",
      `Font collection does not contain family "${family}"${availablePart}`,
    );
  }

  const unpacked: UnpackedCollectionFace[] = [];
  for (const member of matched) {
    if (
      !member.sfnt.tables.has("OS/2") ||
      !member.sfnt.tables.has("head") ||
      !member.sfnt.tables.has("name")
    ) {
      return failCollection(
        "unsupported-font-format",
        `Member font for "${family}" in font collection is missing required SFNT tables`,
      );
    }
    const standaloneBytes = packSfnt(
      member.sfnt.signature,
      sfntTableBytes(member.sfnt.tables, bytes),
    );
    const sha256 = bytesSha256(standaloneBytes);
    const parsed = tryGetOrParseFontBinary(standaloneBytes, sha256);
    if (parsed === undefined) {
      return failCollection(
        "unsupported-font-format",
        `Failed to parse reconstructed SFNT face for "${family}" from font collection`,
      );
    }
    if (parsed.hasFvar && !isSupportedVariableFont(parsed)) {
      return failCollection(
        "unsupported-font-format",
        `Variable font "${family}" inside font collection requires monochrome TrueType outlines`,
      );
    }
    if (parsed.weightClass === undefined) {
      return failCollection(
        "unsupported-font-format",
        `Member font for "${family}" in font collection is missing a valid OS/2 usWeightClass (1..1000)`,
      );
    }
    unpacked.push({
      bytes: standaloneBytes,
      ...(parsed.hasFvar
        ? {}
        : { weight: parsed.weightClass, style: parsed.style }),
      ...(parsed.panose === undefined ? {} : { panose: parsed.panose }),
      pitchFamily: parsed.pitchFamily,
    });
  }
  return unpacked;
}

export type SystemFontMatch = {
  readonly bytes: Uint8Array;
  readonly variable: boolean;
};

/** Prefer a static face across all family models, then use the native family order to break ties. */
export function preferredSystemFontFaces(
  ...families: (readonly SystemFontMatch[])[]
): Uint8Array[] {
  for (const variable of [false, true]) {
    for (const matches of families) {
      const selected = matches.filter((match) => match.variable === variable);
      if (selected.length) return selected.map((match) => match.bytes);
    }
  }
  return [];
}

/** Returns the original single-face SFNT so resolution can pin a variable match on demand. */
export function matchSystemFontFace(
  file: Uint8Array,
  index: number,
  requested: {
    readonly family: string;
    readonly weight: number;
    readonly style: FontFaceStyle;
  },
): SystemFontMatch | undefined {
  if (!Number.isSafeInteger(index) || index < 0 || file.length < 12)
    return undefined;
  let bytes = file;
  if (String.fromCharCode(...file.subarray(0, 4)) === "ttcf") {
    const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
    const count = view.getUint32(8);
    if (index >= count || count > (file.byteLength - 12) / 4) return undefined;
    const member = readSfntDirectoryAt(file, view.getUint32(12 + index * 4));
    bytes = packSfnt(member.signature, sfntTableBytes(member.tables, file));
  } else if (index !== 0) {
    return undefined;
  }
  const parsed = tryGetOrParseFontBinary(bytes);
  if (!parsed?.sfnt || !matchesAnyUnicodeFamily(parsed, requested.family))
    return undefined;
  const variable = parsed.hasFvar;
  if (variable && !isSupportedVariableFont(parsed)) return undefined;
  return supportsFontWeight(parsed, requested.weight) &&
    supportsFontStyle(parsed, requested.style)
    ? { bytes, variable }
    : undefined;
}
