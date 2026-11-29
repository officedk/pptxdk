import { zlibSync } from "fflate";

const pngSignature = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);

/** Encodes row-major straight RGBA bytes as a deterministic 8-bit PNG. */
export function encodeRgbaPng(
  width: number,
  height: number,
  pixels: Uint8Array,
): Uint8Array {
  const stride = width * 4;
  if (
    !Number.isInteger(width) ||
    width <= 0 ||
    width > 0x7fffffff ||
    !Number.isInteger(height) ||
    height <= 0 ||
    height > 0x7fffffff ||
    pixels.length !== stride * height
  ) {
    throw new RangeError("Invalid PNG dimensions or RGBA pixel count");
  }
  const header = new Uint8Array(13);
  const dimensions = new DataView(header.buffer);
  dimensions.setUint32(0, width);
  dimensions.setUint32(4, height);
  header[8] = 8;
  header[9] = 6;
  // Each scanline starts with filter method 0 (the default zero byte).
  const scanlines = new Uint8Array((stride + 1) * height);
  for (let y = 0; y < height; y += 1) {
    scanlines.set(
      pixels.subarray(y * stride, (y + 1) * stride),
      y * (stride + 1) + 1,
    );
  }
  const chunks = [
    pngSignature,
    chunk("IHDR", header),
    chunk("IDAT", zlibSync(scanlines)),
    chunk("IEND", new Uint8Array()),
  ];
  const png = new Uint8Array(
    chunks.reduce((total, bytes) => total + bytes.length, 0),
  );
  let offset = 0;
  for (const bytes of chunks) {
    png.set(bytes, offset);
    offset += bytes.length;
  }
  return png;
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const bytes = new Uint8Array(data.length + 12);
  const view = new DataView(bytes.buffer);
  view.setUint32(0, data.length);
  for (let i = 0; i < 4; i += 1) bytes[i + 4] = type.charCodeAt(i);
  bytes.set(data, 8);
  let crc = 0xffffffff;
  for (const byte of bytes.subarray(4, bytes.length - 4)) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  view.setUint32(bytes.length - 4, crc ^ 0xffffffff);
  return bytes;
}

/** Renders an opaque default poster without external assets or a native codec. */
export function renderMediaPoster(
  width: number,
  height: number,
  pixel: (x: number, y: number) => readonly [number, number, number],
): Uint8Array {
  const pixels = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      pixels.set([...pixel(x, y), 255], (y * width + x) * 4);
    }
  }
  return encodeRgbaPng(width, height, pixels);
}
