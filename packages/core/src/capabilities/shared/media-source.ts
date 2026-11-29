import {
  CapabilityError,
  isImmutableBytes,
  markImmutableBytes,
  resourceSourceSchema,
} from "#/kernel/capability.ts";
import type { MediaAssetExtension } from "#/kernel/codegen.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";

export type MediaFormat = {
  readonly extension: MediaAssetExtension;
  readonly contentType: "video/mp4" | "audio/mp4" | "audio/wav" | "audio/mpeg";
  readonly duration?: number;
};
export type DetectMedia = (bytes: Uint8Array) => MediaFormat | undefined;
export type LoadedMedia =
  | {
      readonly kind: "embedded";
      readonly bytes: Uint8Array;
      readonly format: MediaFormat;
    }
  | { readonly kind: "external"; readonly externalUrl: string };

export function* readMediaSource(
  source: unknown,
  detectMedia: DetectMedia,
): ResolveWork<LoadedMedia> {
  const parsed = resourceSourceSchema.safeParse(source);
  if (!parsed.success) {
    throw new CapabilityError(
      "invalid-resource",
      "Media.src must be a file path, file URL, media bytes, or externalUrl descriptor",
      undefined,
      { field: "src", resourceKind: "media" },
    );
  }
  const data = parsed.data;
  if (typeof data === "object" && "externalUrl" in data) {
    return { kind: "external", externalUrl: data.externalUrl };
  }
  let bytes: Uint8Array;
  try {
    bytes = data instanceof Uint8Array ? data : yield data;
  } catch {
    throw new CapabilityError(
      "invalid-resource",
      "Failed to read media resource",
      undefined,
      { field: "src", resourceKind: "media" },
    );
  }
  const format = detectMedia(bytes);
  if (format === undefined) {
    throw new CapabilityError(
      "invalid-resource",
      "Media resource has an invalid or unsupported container header",
      undefined,
      { field: "src", resourceKind: "media" },
    );
  }
  return {
    kind: "embedded",
    bytes: isImmutableBytes(bytes)
      ? bytes
      : markImmutableBytes(new Uint8Array(bytes)),
    format,
  };
}

function fourcc(view: DataView, start: number): string {
  return String.fromCharCode(
    view.getUint8(start),
    view.getUint8(start + 1),
    view.getUint8(start + 2),
    view.getUint8(start + 3),
  );
}

function* bmffBoxes(view: DataView, start: number, end: number) {
  for (let offset = start; offset + 8 <= end;) {
    const type = fourcc(view, offset + 4);
    const size32 = view.getUint32(offset);
    const header = size32 === 1 ? 16 : 8;
    if (offset + header > end) return;
    const size =
      size32 === 1
        ? Number(view.getBigUint64(offset + 8))
        : size32 === 0
          ? end - offset
          : size32;
    if (size < header || size > end - offset) return;
    const next = offset + size;
    yield { type, dataStart: offset + header, end: next };
    offset = next;
  }
}

/** Reads BMFF brands and the movie duration in milliseconds without decoding media. */
export function readBmffMetadata(bytes: Uint8Array):
  | {
      readonly brands: readonly string[];
      readonly duration?: number;
    }
  | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const entries = bmffBoxes(view, 0, bytes.length);
  const first = entries.next();
  if (first.done === true) return undefined;
  const { type, dataStart, end } = first.value;
  if (type !== "ftyp" || end - dataStart < 8 || (end - dataStart) % 4 !== 0)
    return undefined;
  const brands = [fourcc(view, dataStart)];
  for (let offset = dataStart + 8; offset < end; offset += 4) {
    brands.push(fourcc(view, offset));
  }
  if (brands.some((brand) => !/^[ -~]{4}$/u.test(brand) || brand.trim() === ""))
    return undefined;
  for (const box of entries) {
    if (box.type !== "moov") continue;
    for (const child of bmffBoxes(view, box.dataStart, box.end)) {
      if (child.type !== "mvhd" || child.dataStart === child.end) continue;
      const version = view.getUint8(child.dataStart);
      if (version !== 0 && version !== 1) continue;
      const timescaleOffset = child.dataStart + (version === 0 ? 12 : 20);
      if (timescaleOffset + (version === 0 ? 8 : 12) > child.end) continue;
      const timescale = view.getUint32(timescaleOffset);
      const duration =
        version === 0
          ? BigInt(view.getUint32(timescaleOffset + 4))
          : view.getBigUint64(timescaleOffset + 4);
      if (
        timescale > 0 &&
        duration > 0n &&
        duration !== (version === 0 ? 0xffffffffn : 0xffffffffffffffffn)
      ) {
        return { brands, duration: (Number(duration) * 1000) / timescale };
      }
    }
  }
  return { brands };
}

/** Distinguishes audio-only ISO BMFF files that use a generic ftyp brand. */
export function hasBmffAudioOnlyTracks(bytes: Uint8Array): boolean {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let audio = false;
  for (const box of bmffBoxes(view, 0, bytes.length)) {
    if (box.type !== "moov") continue;
    for (const track of bmffBoxes(view, box.dataStart, box.end)) {
      if (track.type !== "trak") continue;
      for (const media of bmffBoxes(view, track.dataStart, track.end)) {
        if (media.type !== "mdia") continue;
        for (const handler of bmffBoxes(view, media.dataStart, media.end)) {
          if (handler.type !== "hdlr" || handler.end - handler.dataStart < 12)
            continue;
          const kind = fourcc(view, handler.dataStart + 8);
          if (kind === "vide") return false;
          if (kind === "soun") audio = true;
        }
      }
    }
  }
  return audio;
}
