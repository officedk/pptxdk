import {
  bytesSha256,
  CapabilityError,
  encodeRgbaPng,
  isImmutableBytes,
  markImmutableBytes,
  type PaintRasterResource,
} from "@pptxdk/core/kernel";

import { decodeGifFirstFrame } from "#/gif-decoder.ts";
import { decodePng } from "#/png-codec.ts";

const rasterFormat = {
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/gif": "gif",
} as const satisfies Record<PaintRasterResource["contentType"], string>;

const MAX_DIGEST_CACHE_ENTRIES = 128;
const MAX_DIGEST_CACHE_BYTES = 256 * 1024 * 1024;
const JPEG_MAX_MEMORY_MB = 2048;
const JPEG_MAX_RESOLUTION_MP = 100;

type JpegDecoder = {
  readonly decode: (
    jpegData: Uint8Array,
    opts: {
      useTArray: true;
      tolerantDecoding?: boolean;
      maxMemoryUsageInMB?: number;
      maxResolutionInMP?: number;
    },
  ) => {
    readonly width: number;
    readonly height: number;
    readonly data: Uint8Array;
  };
};

type RasterDecoders = {
  readonly jpeg: JpegDecoder;
};

let loadingDecoders: Promise<RasterDecoders> | undefined;

/** Loads the JPEG decoder on demand for embedded JPEG images that need normalization. */
export function loadImageDecoders(): Promise<RasterDecoders> {
  loadingDecoders ??= import("jpeg-js").then((jpeg) => ({ jpeg }));
  return loadingDecoders;
}

// Fast path when identical immutable Uint8Array instances are reused across pages.
const normalizedPngByImmutableBytes = new WeakMap<
  Uint8Array,
  {
    readonly contentType: PaintRasterResource["contentType"];
    readonly pngBytes: Uint8Array;
  }
>();

export type BoundedRasterCache = {
  get(key: string): Uint8Array | undefined;
  set(key: string, bytes: Uint8Array): void;
  readonly entryCount: number;
  readonly totalBytes: number;
};

/**
 * Creates a bounded LRU cache keyed by content digest with both entry-count and
 * cumulative byte-size eviction limits. Entries larger than `maxBytes` bypass caching.
 */
export function createBoundedRasterCache(
  maxEntries: number,
  maxBytes: number,
): BoundedRasterCache {
  const entries = new Map<string, Uint8Array>();
  let totalBytes = 0;
  return {
    get(key: string): Uint8Array | undefined {
      const existing = entries.get(key);
      if (existing === undefined) return undefined;
      entries.delete(key);
      entries.set(key, existing);
      return existing;
    },
    set(key: string, bytes: Uint8Array): void {
      const entryBytes = bytes.byteLength;
      if (entryBytes > maxBytes) return;
      const previous = entries.get(key);
      if (previous !== undefined) {
        totalBytes -= previous.byteLength;
        entries.delete(key);
      }
      while (entries.size >= maxEntries || totalBytes + entryBytes > maxBytes) {
        const oldest = entries.entries().next();
        if (oldest.done) break;
        entries.delete(oldest.value[0]);
        totalBytes -= oldest.value[1].byteLength;
      }
      entries.set(key, bytes);
      totalBytes += entryBytes;
    },
    get entryCount(): number {
      return entries.size;
    },
    get totalBytes(): number {
      return totalBytes;
    },
  };
}

// Bounded LRU cache keyed by (contentType, sha256) so independent Uint8Array copies
// of the same media part decode and re-encode only once without unbounded memory growth.
const normalizedPngByDigest = createBoundedRasterCache(
  MAX_DIGEST_CACHE_ENTRIES,
  MAX_DIGEST_CACHE_BYTES,
);

/**
 * Decodes PNG, JPEG, or static first-frame GIF bytes into normalized PNG bytes for SVG embedding.
 * Throws `preview-corrupt-image` if compressed pixel data is invalid.
 */
export function decodeImageToPngBytes(
  image: PaintRasterResource,
  decoders?: RasterDecoders,
): Uint8Array {
  const format = rasterFormat[image.contentType];
  const immutableSource = isImmutableBytes(image.bytes);
  if (immutableSource) {
    const cached = normalizedPngByImmutableBytes.get(image.bytes);
    if (cached?.contentType === image.contentType) {
      return cached.pngBytes;
    }
  }
  const digestKey = `${image.contentType}:${bytesSha256(image.bytes)}`;
  const digestCached = normalizedPngByDigest.get(digestKey);
  if (digestCached !== undefined) {
    if (immutableSource) {
      normalizedPngByImmutableBytes.set(image.bytes, {
        contentType: image.contentType,
        pngBytes: digestCached,
      });
    }
    return digestCached;
  }
  let decoded: {
    readonly width: number;
    readonly height: number;
    readonly data: Uint8Array;
  };
  try {
    switch (format) {
      case "png":
        decoded = decodePng(image.bytes);
        break;
      case "jpeg":
        if (decoders === undefined) {
          throw new Error("JPEG decoder not loaded");
        }
        decoded = decoders.jpeg.decode(image.bytes, {
          useTArray: true,
          tolerantDecoding: false,
          maxMemoryUsageInMB: JPEG_MAX_MEMORY_MB,
          maxResolutionInMP: JPEG_MAX_RESOLUTION_MP,
        });
        break;
      case "gif":
        decoded = decodeGifFirstFrame(image.bytes);
        break;
    }
  } catch (error) {
    if (error instanceof CapabilityError) {
      throw new CapabilityError(
        error.code,
        error.message,
        error.path,
        error.details ?? { format },
      );
    }
    throw new CapabilityError(
      "preview-corrupt-image",
      error instanceof Error
        ? `Failed to decode ${format.toUpperCase()} image for preview: ${error.message}`
        : `Failed to decode ${format.toUpperCase()} image for preview`,
      undefined,
      { format },
    );
  }

  const pngBytes = encodeRgbaPng(decoded.width, decoded.height, decoded.data);
  markImmutableBytes(pngBytes);
  normalizedPngByDigest.set(digestKey, pngBytes);
  if (immutableSource) {
    normalizedPngByImmutableBytes.set(image.bytes, {
      contentType: image.contentType,
      pngBytes,
    });
  }
  return pngBytes;
}
