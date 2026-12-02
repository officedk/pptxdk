import { packSfnt } from "#/kernel/sfnt.ts";

import { restoreMtxGlyphs } from "./mtx-glyphs.ts";
import { decompressMtxStream } from "./mtx-lzcomp.ts";
import {
  restoreMtxCvt,
  restoreMtxHdmx,
  restoreMtxVdmx,
} from "./mtx-metrics.ts";
import { MtxReader } from "./mtx-stream.ts";

/** Restores a MicroType Express 1.0 font, as stored inside PowerPoint EOT
 * containers. The three streams carry compact tables, pushed values and code.
 * Format reference: https://www.w3.org/submissions/MTX/ */
export function unpackMtx(bytes: Uint8Array): Uint8Array {
  const source = new MtxReader(bytes);
  if (source.byte() !== 3) throw new RangeError("Invalid MTX version");
  const limit = source.uint24();
  const second = source.uint24();
  const third = source.uint24();
  if (second <= source.offset || second > third || third > bytes.length)
    throw new RangeError("Invalid MTX stream offsets");
  const block = decompressMtxStream(
    bytes.subarray(source.offset, second),
    limit,
  );
  const pushes = decompressMtxStream(bytes.subarray(second, third), limit);
  const code = decompressMtxStream(bytes.subarray(third), limit);
  const directory = new MtxReader(block);
  const signature = String.fromCharCode(...directory.take(4));
  if (signature !== "\0\x01\0\0" && signature !== "true")
    throw new RangeError("Invalid MTX SFNT signature");
  const count = directory.word();
  directory.take(6);
  const tables = new Map<string, Uint8Array>();
  for (let i = 0; i < count; i++) {
    const tag = String.fromCharCode(...directory.take(4));
    directory.take(4);
    const offset = directory.uint32();
    const length = directory.uint32();
    if (
      offset + length > block.length ||
      tables.has(tag) ||
      (length && offset < 12 + 16 * count)
    )
      throw new RangeError("Invalid MTX table directory");
    tables.set(tag, block.subarray(offset, offset + length));
  }
  function required(tag: string): Uint8Array {
    const table = tables.get(tag);
    if (table === undefined) throw new RangeError(`Missing MTX ${tag} table`);
    return table;
  }
  function field(tag: string, offset: number): number {
    const table = required(tag);
    return new DataView(
      table.buffer,
      table.byteOffset,
      table.byteLength,
    ).getUint16(offset);
  }
  const head = required("head");
  const glyphCount = field("maxp", 4);
  const { glyf, loca } = restoreMtxGlyphs(
    required("glyf"),
    pushes,
    code,
    glyphCount,
    head,
  );
  tables.set("glyf", glyf);
  tables.set("loca", loca);
  const cvt = tables.get("cvt ");
  if (cvt) tables.set("cvt ", restoreMtxCvt(cvt));
  const hdmx = tables.get("hdmx");
  if (hdmx)
    tables.set(
      "hdmx",
      restoreMtxHdmx(
        hdmx,
        glyphCount,
        field("head", 18),
        field("hhea", 34),
        required("hmtx"),
      ),
    );
  const vdmx = tables.get("VDMX");
  if (vdmx) tables.set("VDMX", restoreMtxVdmx(vdmx));
  return packSfnt(signature, tables);
}
