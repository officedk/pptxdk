const utf8Encoder = new TextEncoder();

function encodeUtf16Be(value: string): Uint8Array {
  const bytes = new Uint8Array(value.length * 2);
  for (let index = 0; index < value.length; index += 1) {
    const code = value.charCodeAt(index);
    bytes[index * 2] = code >>> 8;
    bytes[index * 2 + 1] = code & 0xff;
  }
  return bytes;
}

function concatBytes(parts: readonly Uint8Array[]): Uint8Array {
  let total = 0;
  for (const part of parts) total += part.byteLength;
  const result = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    result.set(part, offset);
    offset += part.byteLength;
  }
  return result;
}

function bytesToHex(bytes: Uint8Array): string {
  let hex = "";
  for (let index = 0; index < bytes.byteLength; index += 1) {
    hex += bytes[index]!.toString(16).padStart(2, "0");
  }
  return hex;
}

function compareBytes(left: Uint8Array, right: Uint8Array): number {
  const limit = Math.min(left.byteLength, right.byteLength);
  for (let index = 0; index < limit; index += 1) {
    const diff = left[index]! - right[index]!;
    if (diff !== 0) return diff;
  }
  return left.byteLength - right.byteLength;
}

/** Windows BMP and full Unicode records share language IDs and UTF-16BE name data. */
export function unicodeNameLocale(
  platform: number,
  encoding: number,
  language: number,
): string | undefined {
  return platform === 0 ||
    (platform === 3 && (encoding === 1 || encoding === 10))
    ? `${platform}/${language}`
    : undefined;
}

/** Rebuilds the OpenType name table with RIBBI names in each existing name language. */
export function instanceNames(
  source: Uint8Array,
  subfamily: string,
  primaryFamily: string | undefined,
): Uint8Array {
  const view = new DataView(
    source.buffer,
    source.byteOffset,
    source.byteLength,
  );
  const format = view.getUint16(0);
  const count = view.getUint16(2);
  const storage = view.getUint16(4);
  const records = new Map<string, { key: Uint8Array; value: Uint8Array }>();
  const languages = new Map<string, Uint8Array>();
  const families = new Map<string, Uint8Array>();
  const readString = (record: number): Uint8Array => {
    const start = storage + view.getUint16(record + 2);
    const end = start + view.getUint16(record);
    if (end > source.byteLength)
      throw new Error("OpenType name string exceeds its table");
    return source.subarray(start, end);
  };
  for (let i = 0; i < count; i++) {
    const record = 6 + i * 12;
    const key = source.subarray(record, record + 8);
    const keyView = new DataView(key.buffer, key.byteOffset, key.byteLength);
    const entry = { key, value: readString(record + 8) };
    records.set(bytesToHex(key), entry);
    const language = bytesToHex(key.subarray(0, 6));
    languages.set(language, key);
    if (keyView.getUint16(6) === 1) {
      families.set(language, entry.value);
      const locale = unicodeNameLocale(
        keyView.getUint16(0),
        keyView.getUint16(2),
        keyView.getUint16(4),
      );
      if (locale !== undefined && !families.has(locale))
        families.set(locale, entry.value);
    }
  }
  for (const [language, key] of languages) {
    const keyView = new DataView(key.buffer, key.byteOffset, key.byteLength);
    const platform = keyView.getUint16(0);
    const encoding = keyView.getUint16(2);
    const locale = unicodeNameLocale(platform, encoding, keyView.getUint16(4));
    const unicode = locale !== undefined;
    if (!unicode && platform !== 1) continue;
    // Some languages translate only the subfamily. Use the primary family when composing their full names.
    const family =
      families.get(language) ??
      (locale === undefined ? undefined : families.get(locale)) ??
      (unicode && primaryFamily ? encodeUtf16Be(primaryFamily) : undefined);
    if (!family) continue;
    const suffix = unicode
      ? encodeUtf16Be(subfamily)
      : utf8Encoder.encode(subfamily);
    const space = unicode ? Uint8Array.of(0, 32) : Uint8Array.of(32);
    for (const [id, value] of [
      [2, suffix],
      [4, concatBytes([family, space, suffix])],
    ] as const) {
      const replacement = new Uint8Array(key);
      new DataView(replacement.buffer).setUint16(6, id);
      records.set(bytesToHex(replacement), { key: replacement, value });
    }
  }

  // Format 1 language tags share the string pool. Preserve their order, since language IDs index into it.
  const languageTags: Uint8Array[] = [];
  if (format === 1) {
    const tags = 6 + count * 12;
    for (let i = 0; i < view.getUint16(tags); i++)
      languageTags.push(readString(tags + 2 + i * 4));
  }
  const tags = 6 + records.size * 12;
  const header = new Uint8Array(
    tags + (format === 1 ? 2 + languageTags.length * 4 : 0),
  );
  const headerView = new DataView(header.buffer);
  headerView.setUint16(0, format);
  headerView.setUint16(2, records.size);
  headerView.setUint16(4, header.byteLength);
  const strings: Uint8Array[] = [];
  const offsets = new Map<string, number>();
  let nextOffset = 0;
  const writeString = (record: number, value: Uint8Array) => {
    const key = bytesToHex(value);
    let offset = offsets.get(key);
    if (offset === undefined) {
      offset = nextOffset;
      offsets.set(key, offset);
      strings.push(value);
      nextOffset += value.byteLength;
    }
    headerView.setUint16(record, value.byteLength);
    headerView.setUint16(record + 2, offset);
  };
  const sorted = [...records.values()].sort((a, b) =>
    compareBytes(a.key, b.key),
  );
  for (const [i, { key, value }] of sorted.entries()) {
    header.set(key, 6 + 12 * i);
    writeString(6 + 12 * i + 8, value);
  }
  if (format === 1) {
    headerView.setUint16(tags, languageTags.length);
    for (const [i, value] of languageTags.entries())
      writeString(tags + 2 + i * 4, value);
  }
  return concatBytes([header, ...strings]);
}
