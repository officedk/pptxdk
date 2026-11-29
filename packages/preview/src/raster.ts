import { createRequire } from "node:module";

import {
  CapabilityError,
  isImmutableBytes,
  markImmutableBytes,
  type PaintRasterResource,
} from "@pptxdk/core/kernel";

import { decodeGifFirstFrame } from "#/gif-decoder.ts";

const rasterFormat = {
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/gif": "gif",
} as const satisfies Record<PaintRasterResource["contentType"], string>;

type RasterDecoders = {
  readonly png: typeof import("pngjs");
  readonly jpeg: typeof import("jpeg-js");
};

let cachedDecoders: RasterDecoders | undefined;
let loadingDecoders: Promise<RasterDecoders> | undefined;

export function loadImageDecoders(): Promise<RasterDecoders> {
  loadingDecoders ??= Promise.all([import("pngjs"), import("jpeg-js")]).then(
    ([png, jpeg]) => ({ png, jpeg }),
  );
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

// A paint without embedded images does not need the pixel decoders.
export function loadImageDecodersSync(): RasterDecoders {
  if (cachedDecoders === undefined) {
    const require = createRequire(import.meta.url);
    cachedDecoders = {
      png: require("pngjs") as typeof import("pngjs"),
      jpeg: require("jpeg-js") as typeof import("jpeg-js"),
    };
  }
  return cachedDecoders;
}

/**
 * Decodes PNG, JPEG, or static first-frame GIF bytes into normalized PNG bytes for SVG embedding.
 * Throws `preview-corrupt-image` if compressed pixel data is invalid.
 */
export function decodeImageToPngBytes(
  image: PaintRasterResource,
  decoders: RasterDecoders,
): Uint8Array {
  const format = rasterFormat[image.contentType];
  const immutableSource = isImmutableBytes(image.bytes);
  if (immutableSource) {
    const cached = normalizedPngByImmutableBytes.get(image.bytes);
    if (cached?.contentType === image.contentType) {
      return cached.pngBytes;
    }
  }
  const { png: pngModule, jpeg: jpegModule } = decoders;
  let decoded: {
    readonly width: number;
    readonly height: number;
    readonly data: Uint8Array;
  };
  try {
    switch (format) {
      case "png":
        decoded = pngModule.PNG.sync.read(Buffer.from(image.bytes));
        break;
      case "jpeg":
        decoded = jpegModule.decode(image.bytes, {
          tolerantDecoding: false,
        });
        break;
      case "gif":
        decoded = decodeGifFirstFrame(image.bytes);
        break;
      default: {
        const exhaustive: never = format;
        return exhaustive;
      }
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

  const normalized = new pngModule.PNG({
    width: decoded.width,
    height: decoded.height,
  });
  normalized.data = Buffer.from(decoded.data);
  const pngBytes = new Uint8Array(pngModule.PNG.sync.write(normalized));
  if (immutableSource) {
    markImmutableBytes(pngBytes);
    normalizedPngByImmutableBytes.set(image.bytes, {
      contentType: image.contentType,
      pngBytes,
    });
  }
  return pngBytes;
}
