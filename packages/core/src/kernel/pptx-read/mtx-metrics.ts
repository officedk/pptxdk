import { MtxBits, MtxReader, MtxWriter } from "./mtx-stream.ts";

export function restoreMtxCvt(table: Uint8Array): Uint8Array {
  const source = new MtxReader(table);
  const count = source.word();
  const out = new MtxWriter();
  let value = 0;
  for (let i = 0; i < count; i++) {
    const code = source.byte();
    let delta = code;
    if (code >= 248) delta = 238 * (code - 247) + source.byte();
    else if (code >= 239) delta = -(238 * (code - 239) + source.byte());
    else if (code === 238) delta = source.signedWord();
    value = (value + delta) & 0xffff;
    out.word(value);
  }
  return out.bytes();
}

function magnitude(bits: MtxBits): number {
  let n = 0;
  while (bits.bit() !== 0) n++;
  return n && bits.bit() ? -n : n;
}

function restoreVersion(table: Uint8Array, version: number): Uint8Array {
  const output = table.slice();
  new DataView(output.buffer).setUint16(0, 0xffff - version);
  return output;
}

export function restoreMtxHdmx(
  table: Uint8Array,
  glyphs: number,
  unitsPerEm: number,
  metricCount: number,
  metrics: Uint8Array,
): Uint8Array {
  const source = new MtxReader(table);
  const version = source.word();
  const count = source.word();
  const size = source.uint32();
  const rowSize = Math.ceil((glyphs + 2) / 4) * 4;
  if (size !== rowSize || (version !== 0 && version !== 0xffff))
    throw new RangeError("Invalid MTX hdmx record layout");
  if (version === 0xffff) {
    source.take(size * count);
    return restoreVersion(table, version);
  }
  const records = source.take(2 * count);
  const bits = new MtxBits(source, true);
  if (
    !unitsPerEm ||
    !metricCount ||
    metricCount > glyphs ||
    metrics.length < metricCount * 4 ||
    glyphs * count > (table.length - source.offset) * 8
  )
    throw new RangeError("Invalid MTX hdmx dimensions");
  const hmtx = new DataView(
    metrics.buffer,
    metrics.byteOffset,
    metrics.byteLength,
  );
  const output = new Uint8Array(8 + size * count);
  output.set(table.subarray(0, 8));
  for (let row = 0; row < count; row++) {
    const start = 8 + row * size;
    const ppem = records[2 * row]!;
    output[start] = ppem;
    output[start + 1] = records[2 * row + 1]!;
    for (let glyph = 0; glyph < glyphs; glyph++) {
      const advance = hmtx.getUint16(4 * Math.min(glyph, metricCount - 1));
      const fixed = Math.floor((64 * ppem * advance) / unitsPerEm + 0.5);
      output[start + 2 + glyph] =
        Math.floor((fixed + 32) / 64) + magnitude(bits);
    }
  }
  return output;
}

export function restoreMtxVdmx(table: Uint8Array): Uint8Array {
  const source = new MtxReader(table);
  const version = source.word();
  const groups = source.word();
  const count = source.word();
  source.take(count * 4);
  const offsets = Array.from({ length: count }, () => source.word());
  if (version >= 0xfffe) return restoreVersion(table, version);
  if (version > 1 || !offsets.length || offsets[0]! < source.offset)
    throw new RangeError("Invalid MTX VDMX header");
  // The CTF header retains the offsets in the expanded table. Groups begin
  // at the first offset, then follow one another in the compressed stream.
  const out = new MtxWriter();
  source.offset = 0;
  out.append(source.take(offsets[0]!));
  const starts = new Set<number>();
  for (let i = 0; i < groups; i++) {
    const entries = source.word();
    const maxMult = source.signedWord();
    const minMult = source.signedWord();
    const bits = new MtxBits(source, true);
    const groupStart = out.length;
    starts.add(groupStart);
    out.word(entries);
    out.word(0);
    let predicted = 8;
    for (let j = 0; j < entries; j++) {
      const ppem = predicted + magnitude(bits);
      const max = Math.trunc((ppem * maxMult + 1024) / 2048) + magnitude(bits);
      const min = -Math.trunc((ppem * minMult + 1024) / 2048) + magnitude(bits);
      out.word(ppem);
      out.word(max);
      out.word(min);
      if (j === 0) out.bytes()[groupStart + 2] = ppem;
      out.bytes()[groupStart + 3] = ppem;
      predicted = ppem + 1;
    }
  }
  if (offsets.some((offset) => !starts.has(offset)))
    throw new RangeError("Invalid MTX VDMX group offset");
  return out.bytes();
}
