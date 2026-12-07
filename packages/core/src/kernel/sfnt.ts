function sfntTableChecksum(bytes: Uint8Array): number {
  const paddedLength = Math.ceil(bytes.byteLength / 4) * 4;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let sum = 0;
  for (let offset = 0; offset < paddedLength; offset += 4) {
    if (offset + 4 <= bytes.byteLength) {
      sum = (sum + view.getUint32(offset)) >>> 0;
    } else {
      let word = 0;
      for (let byte = 0; byte < 4; byte += 1) {
        const value =
          offset + byte < bytes.byteLength ? bytes[offset + byte]! : 0;
        word = (word << 8) | value;
      }
      sum = (sum + (word >>> 0)) >>> 0;
    }
  }
  return sum >>> 0;
}

/** Parses an SFNT table directory into a signature and map of table slices, or returns `undefined` if malformed. */
export function readSfntTables(bytes: Uint8Array):
  | {
      readonly signature: string;
      readonly tables: Map<string, Uint8Array>;
    }
  | undefined {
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
  const tables = new Map<string, Uint8Array>();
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
    tables.set(tag, bytes.subarray(offset, offset + length));
  }
  return { signature, tables };
}

/** Builds a standalone SFNT with sorted, aligned tables and fresh checksums. */
export function packSfnt(
  signature: string,
  tables: ReadonlyMap<string, Uint8Array>,
): Uint8Array {
  const sorted = [...tables.entries()].toSorted(([a], [b]) =>
    a < b ? -1 : a > b ? 1 : 0,
  );
  const numTables = sorted.length;
  const headerSize = 12 + numTables * 16;
  let totalSize = headerSize;
  for (const [, record] of sorted) {
    totalSize += Math.ceil(record.length / 4) * 4;
  }

  const output = new Uint8Array(totalSize);
  const view = new DataView(output.buffer);
  for (let i = 0; i < 4; i += 1) {
    output[i] = signature.charCodeAt(i);
  }
  view.setUint16(4, numTables);
  const entrySelector = Math.floor(Math.log2(Math.max(1, numTables)));
  const searchRange = (1 << entrySelector) * 16;
  view.setUint16(6, searchRange);
  view.setUint16(8, entrySelector);
  view.setUint16(10, numTables * 16 - searchRange);

  let dataOffset = headerSize;
  let headOffset: number | undefined;
  for (let index = 0; index < sorted.length; index += 1) {
    const [tag, slice] = sorted[index]!;
    const tableBytes =
      tag === "head" && slice.byteLength >= 12 ? new Uint8Array(slice) : slice;
    if (tag === "head" && tableBytes.byteLength >= 12) {
      new DataView(tableBytes.buffer).setUint32(8, 0);
      headOffset = dataOffset;
    }
    output.set(tableBytes, dataOffset);
    const recordOffset = 12 + index * 16;
    for (let i = 0; i < 4; i += 1) {
      output[recordOffset + i] = tag.charCodeAt(i);
    }
    view.setUint32(recordOffset + 4, sfntTableChecksum(tableBytes));
    view.setUint32(recordOffset + 8, dataOffset);
    view.setUint32(recordOffset + 12, tableBytes.byteLength);
    dataOffset += Math.ceil(tableBytes.byteLength / 4) * 4;
  }

  if (headOffset !== undefined) {
    const adjustment = (0xb1b0afba - sfntTableChecksum(output)) >>> 0;
    view.setUint32(headOffset + 8, adjustment);
  }
  return output;
}
