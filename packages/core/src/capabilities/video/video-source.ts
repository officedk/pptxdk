import { readImageBytes } from "#/capabilities/shared/image-decode.ts";
import { renderMediaPoster } from "#/capabilities/shared/media-poster.ts";
import {
  readBmffMetadata,
  type MediaFormat,
} from "#/capabilities/shared/media-source.ts";

const mp4Brand = /^(?:iso[m2-9]|mp4[12]|avc1|dash|M4V |MSNV)$/u;

export function detectVideo(bytes: Uint8Array): MediaFormat | undefined {
  const info = readBmffMetadata(bytes);
  if (
    info === undefined ||
    !info.brands.some((brand) => mp4Brand.test(brand)) ||
    ["qt  ", "M4A ", "M4B "].includes(info.brands[0]!)
  ) {
    return undefined;
  }
  return {
    extension: "mp4",
    contentType: "video/mp4",
    ...(info.duration === undefined ? {} : { duration: info.duration }),
  };
}

let poster: ReturnType<typeof readImageBytes> | undefined;

export function defaultVideoPoster() {
  poster ??= readImageBytes(
    renderMediaPoster(320, 180, (x, y) => {
      const dx = x - 160;
      const dy = Math.abs(y - 90);
      if (dx >= -9 && dx <= 16 - 1.5 * dy) return [255, 255, 255];
      if (dx * dx + dy * dy <= 31 * 31) return [57, 76, 105];
      return [26, 36, 53];
    }),
  );
  return poster;
}
