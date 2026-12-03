import {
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

type JpegDecoder = {
  readonly decode: (
    jpegData: Uint8Array,
    opts: {
      useTArray: true;
      tolerantDecoding?: boolean;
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

// Images reused across pages share their normalized PNG bytes.
const normalizedPngByImmutableBytes = new WeakMap<
  Uint8Array,
  {
    readonly contentType: PaintRasterResource["contentType"];
    readonly pngBytes: Uint8Array;
  }
>();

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
  if (immutableSource) {
    markImmutableBytes(pngBytes);
    normalizedPngByImmutableBytes.set(image.bytes, {
      contentType: image.contentType,
      pngBytes,
    });
  }
  return pngBytes;
}
