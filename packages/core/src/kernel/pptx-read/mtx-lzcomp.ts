import { MtxBits, MtxReader } from "./mtx-stream.ts";

/** Node positions are in descending weight order. Siblings occupy adjacent positions. */
class AdaptiveHuffman {
  private readonly parent: Uint16Array;
  private readonly child: Int16Array;
  private readonly weight: Uint32Array;
  private readonly leaves: Uint16Array;

  constructor(size: number) {
    this.parent = new Uint16Array(size * 2);
    this.child = new Int16Array(size * 2);
    this.weight = new Uint32Array(size * 2);
    this.leaves = new Uint16Array(size);
    for (let node = size * 2 - 1; node > 0; node--) {
      this.parent[node] = node >> 1;
      if (node >= size) {
        const symbol = node - size;
        this.leaves[symbol] = node;
        this.child[node] = ~symbol;
        this.weight[node] = 1;
      } else {
        this.child[node] = node * 2;
        this.weight[node] = this.weight[node * 2]! + this.weight[node * 2 + 1]!;
      }
    }
    // Appendix C specifies different initial distributions for the byte/copy
    // alphabet and the two eight-symbol length and distance alphabets.
    if (size > 256) {
      this.update(this.leaves[256]!);
      this.update(this.leaves[257]!);
      for (let i = 0; i < 12; i++) this.update(this.leaves[size - 3]!);
      for (let i = 0; i < 6; i++) this.update(this.leaves[size - 2]!);
    } else {
      for (let i = 0; i < 2 * size; i++) this.update(this.leaves[i % size]!);
    }
  }

  read(bits: MtxBits): number {
    let node = 1;
    while (this.child[node]! >= 0) node = this.child[node]! + bits.bit();
    const symbol = ~this.child[node]!;
    this.update(node);
    return symbol;
  }

  private attach(node: number, child: number): void {
    this.child[node] = child;
    if (child < 0) this.leaves[~child] = node;
    else {
      this.parent[child] = node;
      this.parent[child + 1] = node;
    }
  }

  private update(node: number): void {
    while (node > 1) {
      const weight = this.weight[node]!;
      let leader = node;
      while (this.weight[leader - 1] === weight) leader--;
      if (leader !== node) {
        const child = this.child[node]!;
        this.attach(node, this.child[leader]!);
        this.attach(leader, child);
        node = leader;
      }
      this.weight[node] = weight + 1;
      node = this.parent[node]!;
    }
    this.weight[1] = this.weight[1]! + 1;
  }
}

const preload = new Uint8Array(7168);
let cursor = 0;
for (let high = 0; high < 32; high++) {
  for (let low = 0; low < 96; low++) {
    preload[cursor++] = high;
    preload[cursor++] = low;
  }
}
for (let value = 0; value < 256; value++) {
  preload.fill(value, cursor, cursor + 4);
  cursor += 4;
}

function expandRuns(bytes: Uint8Array): Uint8Array {
  const source = new MtxReader(bytes);
  const escape = source.byte();
  // Measure before allocating. A run is represented by escape/count/value;
  // escape/zero represents one literal escape byte.
  function pass(output?: Uint8Array): number {
    let pos = 0;
    source.offset = 1;
    while (source.offset < bytes.length) {
      let value = source.byte();
      let count = 1;
      if (value === escape) {
        const repeated = source.byte();
        if (repeated > 0) {
          count = repeated;
          value = source.byte();
        }
      }
      output?.fill(value, pos, pos + count);
      pos += count;
    }
    return pos;
  }
  const output = new Uint8Array(pass());
  pass(output);
  return output;
}

/** Decodes one of the three independent MicroType Express LZCOMP streams. */
export function decompressMtxStream(
  bytes: Uint8Array,
  copyLimit: number,
): Uint8Array {
  if (bytes.length === 0) return bytes;
  const bits = new MtxBits(new MtxReader(bytes));
  const hasRuns = bits.bit() === 1;
  let length = 0;
  for (let i = 0; i < 24; i++) length = length * 2 + bits.bit();
  const groups = Math.max(1, Math.ceil(Math.log2(Math.max(1, length)) / 3));
  const duplicate = 256 + 8 * groups;
  const symbols = new AdaptiveHuffman(duplicate + 3);
  const lengths = new AdaptiveHuffman(8);
  const distances = new AdaptiveHuffman(8);
  const history = new Uint8Array(preload.length + length);
  history.set(preload);
  let pos = preload.length;
  while (pos < history.length) {
    const symbol = symbols.read(bits);
    if (symbol < 256) {
      history[pos++] = symbol;
    } else if (symbol >= duplicate) {
      const distance = (symbol - duplicate + 1) * 2;
      history[pos] = history[pos - distance]!;
      pos++;
    } else {
      let part = (symbol - 256) & 7;
      let count = part & 3;
      while (part & 4) {
        part = lengths.read(bits);
        count = count * 4 + (part & 3);
        if (count > length) throw new RangeError("Invalid MTX copy length");
      }
      let distance = 0;
      const digits = 1 + ((symbol - 256) >> 3);
      for (let i = 0; i < digits; i++)
        distance = distance * 8 + distances.read(bits);
      distance++;
      count += distance >= 512 ? 3 : 2;
      const back = distance + count - 1;
      if (back > pos || back > copyLimit || count > history.length - pos)
        throw new RangeError("Invalid MTX copy range");
      history.copyWithin(pos, pos - back, pos - back + count);
      pos += count;
    }
  }
  const output = history.subarray(preload.length);
  return hasRuns ? expandRuns(output) : output;
}
