import { MtxReader, MtxWriter } from "./mtx-stream.ts";

function pushValue(stream: MtxReader, code: number): number {
  if (code === 253) return stream.signedWord();
  const negative = code === 250;
  if (negative) code = stream.byte();
  let magnitude = code;
  if (code >= 254) magnitude = (256 - code) * 250 + stream.byte();
  else if (code >= 250) throw new RangeError("Invalid MTX push value");
  return negative ? -magnitude : magnitude;
}

function writeInstructions(
  glyph: MtxReader,
  pushes: MtxReader,
  code: MtxReader,
  output: MtxWriter,
): void {
  const count = glyph.packedWord();
  const suffix = code.take(glyph.packedWord());
  const values = new Int16Array(count);
  for (let index = 0; index < count;) {
    const prefix = pushes.byte();
    if (prefix !== 251 && prefix !== 252) {
      values[index++] = pushValue(pushes, prefix);
      continue;
    }
    const repeats = prefix === 251 ? 1 : 2;
    if (index < 2 || index + 1 + 2 * repeats > count)
      throw new RangeError("Invalid MTX hop code");
    const repeated = values[index - 2]!;
    values[index++] = repeated;
    for (let i = 0; i < repeats; i++) {
      values[index++] = pushValue(pushes, pushes.byte());
      values[index++] = repeated;
    }
  }
  const prefix = new MtxWriter();
  const fitsByte = (n: number) => n >= 0 && n <= 255;
  for (let first = 0; first < count;) {
    const small = fitsByte(values[first]!);
    let end = first + 1;
    while (end < count && end - first < 255 && fitsByte(values[end]!) === small)
      end++;
    const length = end - first;
    if (length <= 8) prefix.byte((small ? 0xb0 : 0xb8) + length - 1);
    else {
      prefix.byte(small ? 0x40 : 0x41);
      prefix.byte(length);
    }
    while (first < end) {
      const n = values[first++]!;
      if (small) prefix.byte(n);
      else prefix.word(n);
    }
  }
  const size = prefix.length + suffix.length;
  if (size > 65535)
    throw new RangeError("MTX glyph instructions exceed TrueType length");
  output.word(size);
  output.append(prefix.bytes());
  output.append(suffix);
}

/** The high seven bits of the triplet index select magnitude ranges. Its low
 * bits give the signs. One-axis records use bit zero for their sole sign. */
function triplet(source: MtxReader, index: number): [number, number] {
  const byte = source.byte();
  if (index < 20) {
    const magnitude = ((index % 10) >> 1) * 256 + byte;
    const value = index & 1 ? magnitude : -magnitude;
    return index < 10 ? [0, value] : [value, 0];
  }
  let x: number;
  let y: number;
  if (index < 84) {
    const group = index - 20;
    x = 1 + (group & 0x30) + (byte >> 4);
    y = 1 + ((group & 0x0c) << 2) + (byte & 15);
  } else if (index < 120) {
    const group = index - 84;
    x = 1 + Math.floor(group / 12) * 256 + byte;
    y = 1 + ((group >> 2) % 3) * 256 + source.byte();
  } else if (index < 124) {
    const middle = source.byte();
    x = byte * 16 + (middle >> 4);
    y = (middle & 15) * 256 + source.byte();
  } else {
    x = byte * 256 + source.byte();
    y = source.word();
  }
  return [index & 1 ? x : -x, index & 2 ? y : -y];
}

function coordinate(writer: MtxWriter, delta: number): number {
  // Bit zero denotes a short coordinate; bit one denotes positive or unchanged.
  if (delta === 0) return 2;
  if (Math.abs(delta) < 256) {
    writer.byte(Math.abs(delta));
    return delta > 0 ? 3 : 1;
  }
  writer.word(delta);
  return 0;
}

function simpleGlyph(
  contours: number,
  box: Uint8Array | undefined,
  glyph: MtxReader,
  pushes: MtxReader,
  code: MtxReader,
  out: MtxWriter,
): void {
  if (contours === 0) return;
  const ends = new MtxWriter();
  let last = 0;
  for (let i = 0; i < contours; i++) {
    const delta = glyph.packedWord();
    if (i > 0 && delta === 0) throw new RangeError("Empty MTX contour");
    last += delta;
    if (last >= 65535) throw new RangeError("Too many MTX glyph points");
    ends.word(last);
  }
  const triplets = glyph.take(last + 1);
  const flags = new Uint8Array(triplets.length);
  const xs = new MtxWriter();
  const ys = new MtxWriter();
  let x = 0,
    y = 0;
  let minX = Infinity,
    maxX = -Infinity,
    minY = Infinity,
    maxY = -Infinity;
  for (const [i, flag] of triplets.entries()) {
    const [dx, dy] = triplet(glyph, flag & 127);
    x = ((x + dx) << 16) >> 16;
    y = ((y + dy) << 16) >> 16;
    minX = Math.min(minX, x);
    minY = Math.min(minY, y);
    maxX = Math.max(maxX, x);
    maxY = Math.max(maxY, y);
    const xf = coordinate(xs, dx),
      yf = coordinate(ys, dy);
    flags[i] =
      (flag < 128 ? 1 : 0) |
      ((xf & 1) << 1) |
      ((yf & 1) << 2) |
      ((xf & 2) << 3) |
      ((yf & 2) << 4);
  }
  out.word(contours);
  if (box !== undefined) out.append(box);
  else for (const value of [minX, minY, maxX, maxY]) out.word(value);
  out.append(ends.bytes());
  writeInstructions(glyph, pushes, code, out);
  out.append(flags);
  out.append(xs.bytes());
  out.append(ys.bytes());
}

function compositeGlyph(
  glyph: MtxReader,
  pushes: MtxReader,
  code: MtxReader,
  out: MtxWriter,
  glyphCount: number,
): void {
  out.word(-1);
  out.append(glyph.take(8));
  let flags: number;
  let hasInstructions = false;
  do {
    flags = glyph.word();
    const component = glyph.word();
    if (component >= glyphCount)
      throw new RangeError("Invalid MTX component glyph");
    out.word(flags);
    out.word(component);
    const argumentsSize = flags & 1 ? 4 : 2;
    const transformSize = flags & 8 ? 2 : flags & 64 ? 4 : flags & 128 ? 8 : 0;
    out.append(glyph.take(argumentsSize + transformSize));
    hasInstructions ||= (flags & 256) !== 0;
  } while (flags & 32);
  if (hasInstructions) writeInstructions(glyph, pushes, code, out);
}

/** Restores glyph outlines and their interleaved hint streams in glyph ID order. */
export function restoreMtxGlyphs(
  outlines: Uint8Array,
  pushData: Uint8Array,
  programData: Uint8Array,
  count: number,
  head: Uint8Array,
): { glyf: Uint8Array; loca: Uint8Array } {
  const glyph = new MtxReader(outlines);
  const pushes = new MtxReader(pushData);
  const code = new MtxReader(programData);
  const offsets = new Uint32Array(count + 1);
  const out = new MtxWriter();
  for (let i = 0; i < count; i++) {
    let contours = glyph.signedWord();
    if (contours === -1) compositeGlyph(glyph, pushes, code, out, count);
    else {
      let box: Uint8Array | undefined;
      if (contours === 0x7fff) {
        contours = glyph.signedWord();
        box = glyph.take(8);
      }
      if (contours < 0) throw new RangeError("Invalid MTX contour count");
      simpleGlyph(contours, box, glyph, pushes, code, out);
    }
    if (out.length % 2 !== 0) out.byte(0);
    offsets[i + 1] = out.length;
  }
  if (
    glyph.offset !== outlines.length ||
    pushes.offset !== pushData.length ||
    code.offset !== programData.length
  )
    throw new RangeError("MTX glyph stream length mismatch");
  const view = new DataView(head.buffer, head.byteOffset, head.byteLength);
  const format = view.getInt16(50);
  if (format !== 0 && format !== 1)
    throw new RangeError("Invalid MTX loca format");
  const long = format === 1 || out.length > 0x1fffe;
  view.setInt16(50, long ? 1 : 0);
  const loca = new Uint8Array(offsets.length * (long ? 4 : 2));
  const directory = new DataView(loca.buffer);
  for (const [i, offset] of offsets.entries()) {
    if (long) directory.setUint32(i * 4, offset);
    else directory.setUint16(i * 2, offset / 2);
  }
  return { glyf: out.bytes(), loca };
}
