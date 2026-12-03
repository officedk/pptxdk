import { inflateSync } from "fflate";

import { base64ToBytes } from "#/kernel/capability.ts";

type HarfBuzzSubset = {
  readonly memory: WebAssembly.Memory;
  malloc(size: number): number;
  free(pointer: number): void;
  hb_blob_create(
    data: number,
    length: number,
    mode: number,
    userData: number,
    destroy: number,
  ): number;
  hb_blob_destroy(blob: number): void;
  hb_blob_get_data(blob: number, length: number): number;
  hb_blob_get_length(blob: number): number;
  hb_face_create(blob: number, index: number): number;
  hb_face_destroy(face: number): void;
  hb_face_reference_blob(face: number): number;
  hb_set_add(set: number, codePoint: number): void;
  hb_subset_input_create_or_fail(): number;
  hb_subset_input_destroy(input: number): void;
  hb_subset_input_unicode_set(input: number): number;
  hb_set_clear(set: number): void;
  hb_set_invert(set: number): void;
  hb_subset_input_set(input: number, kind: number): number;
  hb_subset_input_keep_everything(input: number): void;
  hb_subset_input_pin_axis_location(
    input: number,
    face: number,
    axis: number,
    value: number,
  ): number;
  hb_subset_or_fail(face: number, input: number): number;
};

const hbMemoryModeReadonly = 1;
const hbSubsetSetNameLanguageIds = 5;
let loadedHarfBuzzSubset: HarfBuzzSubset | undefined;
let pendingHarfBuzzSubset: Promise<HarfBuzzSubset> | undefined;

function axisTagToUint32(tag: string): number {
  return (
    (((tag.charCodeAt(0) & 0xff) << 24) |
      ((tag.charCodeAt(1) & 0xff) << 16) |
      ((tag.charCodeAt(2) & 0xff) << 8) |
      (tag.charCodeAt(3) & 0xff)) >>>
    0
  );
}

async function loadHarfBuzzSubset(): Promise<HarfBuzzSubset> {
  const { harfbuzzSubsetWasmBase64 } =
    await import("./harfbuzz-subset-wasm.ts");
  const wasmBytes = inflateSync(base64ToBytes(harfbuzzSubsetWasmBase64));
  const { instance } = await WebAssembly.instantiate(wasmBytes as BufferSource);
  return (loadedHarfBuzzSubset ??=
    instance.exports as unknown as HarfBuzzSubset);
}

async function awaitHarfBuzzSubset(
  signal?: AbortSignal,
): Promise<HarfBuzzSubset> {
  signal?.throwIfAborted();
  if (loadedHarfBuzzSubset !== undefined) {
    return loadedHarfBuzzSubset;
  }
  pendingHarfBuzzSubset ??= loadHarfBuzzSubset().catch((error: unknown) => {
    pendingHarfBuzzSubset = undefined;
    throw error;
  });
  const initialization = pendingHarfBuzzSubset;
  if (signal === undefined) {
    return initialization;
  }
  let onAbort: (() => void) | undefined;
  try {
    const hb = await new Promise<HarfBuzzSubset>((resolve, reject) => {
      onAbort = () => reject(signal.reason);
      signal.addEventListener("abort", onAbort, { once: true });
      if (signal.aborted) {
        onAbort();
        return;
      }
      void initialization.then(resolve, reject);
    });
    signal.throwIfAborted();
    return hb;
  } finally {
    if (onAbort !== undefined) {
      signal.removeEventListener("abort", onAbort);
    }
  }
}

/** Returns whether the shared HarfBuzz subsetter WASM instance is already initialized. */
export function isHarfBuzzSubsetLoaded(): boolean {
  return loadedHarfBuzzSubset !== undefined;
}

/** Asynchronously compiles and instantiates the shared HarfBuzz subsetter WASM module once. */
export async function prewarmHarfBuzzSubset(
  signal?: AbortSignal,
): Promise<void> {
  await awaitHarfBuzzSubset(signal);
}

/** Subsets font bytes to retain real TrueType glyphs and their layout closure according to a set of Unicode characters. */
export async function subsetFont(
  fontBytes: Uint8Array,
  characters: string,
  signal?: AbortSignal,
): Promise<Uint8Array> {
  const hb = await awaitHarfBuzzSubset(signal);
  return subsetWithHarfBuzz(hb, fontBytes, characters);
}

/** Instantiates a variable font face using the already-prewarmed HarfBuzz subsetter WASM module. */
export function instantiateFont(
  fontBytes: Uint8Array,
  coordinates: ReadonlyMap<string, number>,
): Uint8Array {
  if (loadedHarfBuzzSubset === undefined) {
    throw new Error(
      "HarfBuzz subset WASM must be prewarmed asynchronously before instantiating variable fonts",
    );
  }
  return subsetWithHarfBuzz(loadedHarfBuzzSubset, fontBytes, coordinates);
}

function subsetWithHarfBuzz(
  hb: HarfBuzzSubset,
  fontBytes: Uint8Array,
  selection: string | ReadonlyMap<string, number>,
): Uint8Array {
  if (fontBytes.byteLength === 0) throw new Error("Font data is empty");

  const fontPointer = hb.malloc(fontBytes.byteLength);
  if (fontPointer === 0)
    throw new Error("HarfBuzz failed to allocate font memory");

  let sourceBlob = 0;
  let sourceFace = 0;
  let input = 0;
  let subsetFace = 0;
  let subsetBlob = 0;
  try {
    new Uint8Array(hb.memory.buffer, fontPointer, fontBytes.byteLength).set(
      fontBytes,
    );
    sourceBlob = hb.hb_blob_create(
      fontPointer,
      fontBytes.byteLength,
      hbMemoryModeReadonly,
      0,
      0,
    );
    if (sourceBlob === 0) throw new Error("HarfBuzz failed to read font data");

    sourceFace = hb.hb_face_create(sourceBlob, 0);
    if (sourceFace === 0) throw new Error("HarfBuzz failed to read font face");
    hb.hb_blob_destroy(sourceBlob);
    sourceBlob = 0;

    input = hb.hb_subset_input_create_or_fail();
    if (input === 0) throw new Error("HarfBuzz failed to create subset input");
    if (typeof selection === "string") {
      // A character subset still needs the localized legacy family and RIBBI names used by Office.
      const languages = hb.hb_subset_input_set(
        input,
        hbSubsetSetNameLanguageIds,
      );
      hb.hb_set_clear(languages);
      hb.hb_set_invert(languages);
      const unicodeSet = hb.hb_subset_input_unicode_set(input);
      if (unicodeSet === 0)
        throw new Error("HarfBuzz failed to create unicode set");
      for (const character of new Set(selection)) {
        hb.hb_set_add(unicodeSet, character.codePointAt(0)!);
      }
    } else {
      hb.hb_subset_input_keep_everything(input);
      for (const [tag, value] of selection) {
        const axis = axisTagToUint32(tag);
        if (
          !hb.hb_subset_input_pin_axis_location(input, sourceFace, axis, value)
        ) {
          throw new Error(`HarfBuzz failed to pin ${tag} to ${value}`);
        }
      }
    }

    subsetFace = hb.hb_subset_or_fail(sourceFace, input);
    if (subsetFace === 0)
      throw new Error("HarfBuzz failed to generate font subset");
    subsetBlob = hb.hb_face_reference_blob(subsetFace);
    if (subsetBlob === 0)
      throw new Error("HarfBuzz failed to reference subset blob");
    const length = hb.hb_blob_get_length(subsetBlob);
    const pointer = hb.hb_blob_get_data(subsetBlob, 0);
    if (length === 0 || pointer === 0) {
      throw new Error("HarfBuzz returned empty font subset");
    }
    return new Uint8Array(hb.memory.buffer, pointer, length).slice();
  } finally {
    if (subsetBlob !== 0) hb.hb_blob_destroy(subsetBlob);
    if (subsetFace !== 0) hb.hb_face_destroy(subsetFace);
    if (input !== 0) hb.hb_subset_input_destroy(input);
    if (sourceFace !== 0) hb.hb_face_destroy(sourceFace);
    if (sourceBlob !== 0) hb.hb_blob_destroy(sourceBlob);
    hb.free(fontPointer);
  }
}
