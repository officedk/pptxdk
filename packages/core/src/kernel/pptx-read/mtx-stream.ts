/** Bounds are relative to the current table or compressed stream, not the backing buffer. */
export class MtxReader {
  readonly bytes: Uint8Array;
  offset = 0;

  constructor(bytes: Uint8Array) {
    this.bytes = bytes;
  }

  take(length: number): Uint8Array {
    if (length < 0 || length > this.bytes.length - this.offset)
      throw new RangeError("Truncated MTX table");
    const start = this.offset;
    this.offset += length;
    return this.bytes.subarray(start, this.offset);
  }

  byte(): number {
    if (this.offset >= this.bytes.length)
      throw new RangeError("Truncated MTX stream");
    return this.bytes[this.offset++]!;
  }

  word(): number {
    return this.byte() * 256 + this.byte();
  }

  signedWord(): number {
    return (this.word() << 16) >> 16;
  }

  uint24(): number {
    return this.word() * 256 + this.byte();
  }

  uint32(): number {
    return this.word() * 65536 + this.word();
  }

  packedWord(): number {
    const code = this.byte();
    if (code === 253) return this.word();
    if (code >= 254) return this.byte() + (256 - code) * 253;
    return code;
  }
}

export class MtxBits {
  readonly source: MtxReader;
  readonly lsbFirst: boolean;
  private current = 0;
  private remaining = 0;

  constructor(source: MtxReader, lsbFirst = false) {
    this.source = source;
    this.lsbFirst = lsbFirst;
  }

  bit(): number {
    if (this.remaining === 0) {
      this.current = this.source.byte();
      this.remaining = 8;
    }
    this.remaining--;
    const shift = this.lsbFirst ? 7 - this.remaining : this.remaining;
    return (this.current >> shift) & 1;
  }
}

/** Writes big-endian TrueType fields without retaining a JS number per output byte. */
export class MtxWriter {
  private data = new Uint8Array(256);
  length = 0;

  private reserve(size: number): void {
    const needed = this.length + size;
    if (needed > this.data.length) {
      const next = new Uint8Array(Math.max(needed, this.data.length * 2));
      next.set(this.data);
      this.data = next;
    }
  }

  byte(value: number): void {
    this.reserve(1);
    this.data[this.length++] = value;
  }

  word(value: number): void {
    this.reserve(2);
    this.data[this.length++] = value >> 8;
    this.data[this.length++] = value;
  }

  append(bytes: Uint8Array): void {
    this.reserve(bytes.length);
    this.data.set(bytes, this.length);
    this.length += bytes.length;
  }

  bytes(): Uint8Array {
    return this.data.subarray(0, this.length);
  }
}
