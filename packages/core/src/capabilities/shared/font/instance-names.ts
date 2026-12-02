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
  const input = Buffer.from(
    source.buffer,
    source.byteOffset,
    source.byteLength,
  );
  const format = input.readUInt16BE(0);
  const count = input.readUInt16BE(2);
  const storage = input.readUInt16BE(4);
  const records = new Map<string, { key: Buffer; value: Buffer }>();
  const languages = new Map<string, Buffer>();
  const families = new Map<string, Buffer>();
  const readString = (record: number) => {
    const start = storage + input.readUInt16BE(record + 2);
    const end = start + input.readUInt16BE(record);
    if (end > input.length)
      throw new Error("OpenType name string exceeds its table");
    return input.subarray(start, end);
  };
  for (let i = 0; i < count; i++) {
    const record = 6 + i * 12;
    const key = input.subarray(record, record + 8);
    const entry = { key, value: readString(record + 8) };
    records.set(key.toString("hex"), entry);
    const language = key.toString("hex", 0, 6);
    languages.set(language, key);
    if (key.readUInt16BE(6) === 1) {
      families.set(language, entry.value);
      const locale = unicodeNameLocale(
        key.readUInt16BE(0),
        key.readUInt16BE(2),
        key.readUInt16BE(4),
      );
      if (locale !== undefined && !families.has(locale))
        families.set(locale, entry.value);
    }
  }
  for (const [language, key] of languages) {
    const platform = key.readUInt16BE(0);
    const encoding = key.readUInt16BE(2);
    const locale = unicodeNameLocale(platform, encoding, key.readUInt16BE(4));
    const unicode = locale !== undefined;
    if (!unicode && platform !== 1) continue;
    // Some languages translate only the subfamily. Use the primary family when composing their full names.
    const family =
      families.get(language) ??
      (locale === undefined ? undefined : families.get(locale)) ??
      (unicode && primaryFamily
        ? Buffer.from(primaryFamily, "utf16le").swap16()
        : undefined);
    if (!family) continue;
    const suffix = unicode
      ? Buffer.from(subfamily, "utf16le").swap16()
      : Buffer.from(subfamily);
    const space = unicode ? Buffer.from([0, 32]) : Buffer.from([32]);
    for (const [id, value] of [
      [2, suffix],
      [4, Buffer.concat([family, space, suffix])],
    ] as const) {
      const replacement = Buffer.from(key);
      replacement.writeUInt16BE(id, 6);
      records.set(replacement.toString("hex"), { key: replacement, value });
    }
  }

  // Format 1 language tags share the string pool. Preserve their order, since language IDs index into it.
  const languageTags: Buffer[] = [];
  if (format === 1) {
    const tags = 6 + count * 12;
    for (let i = 0; i < input.readUInt16BE(tags); i++)
      languageTags.push(readString(tags + 2 + i * 4));
  }
  const tags = 6 + records.size * 12;
  const header = Buffer.alloc(
    tags + (format === 1 ? 2 + languageTags.length * 4 : 0),
  );
  header.writeUInt16BE(format, 0);
  header.writeUInt16BE(records.size, 2);
  header.writeUInt16BE(header.length, 4);
  const strings: Buffer[] = [];
  const offsets = new Map<string, number>();
  let nextOffset = 0;
  const writeString = (record: number, value: Buffer) => {
    const key = value.toString("hex");
    let offset = offsets.get(key);
    if (offset === undefined) {
      offset = nextOffset;
      offsets.set(key, offset);
      strings.push(value);
      nextOffset += value.length;
    }
    header.writeUInt16BE(value.length, record);
    header.writeUInt16BE(offset, record + 2);
  };
  const sorted = [...records.values()].sort((a, b) => a.key.compare(b.key));
  for (const [i, { key, value }] of sorted.entries()) {
    key.copy(header, 6 + 12 * i);
    writeString(6 + 12 * i + 8, value);
  }
  if (format === 1) {
    header.writeUInt16BE(languageTags.length, tags);
    for (const [i, value] of languageTags.entries())
      writeString(tags + 2 + i * 4, value);
  }
  return Buffer.concat([header, ...strings]);
}
