import { readImageBytes } from "#/capabilities/shared/image-decode.ts";
import { renderMediaPoster } from "#/capabilities/shared/media-poster.ts";
import {
  hasBmffAudioOnlyTracks,
  readBmffMetadata,
  type MediaFormat,
} from "#/capabilities/shared/media-source.ts";
import type { AudioContentType } from "#/kernel/types.ts";

const formats = {
  wav: { extension: "wav", contentType: "audio/wav" },
  mp3: { extension: "mp3", contentType: "audio/mpeg" },
  m4a: { extension: "m4a", contentType: "audio/mp4" },
} as const;

export function linkedAudioContentType(
  url: string,
): AudioContentType | undefined {
  const path = url.split(/[?#]/u, 1)[0]!;
  const suffix = /\.(wav|mp3|m4a)$/iu.exec(path)?.[1]?.toLowerCase();
  if (suffix === "wav" || suffix === "mp3" || suffix === "m4a") {
    return formats[suffix].contentType;
  }
  return undefined;
}

function waveDuration(bytes: Buffer): number | undefined {
  let byteRate: number | undefined;
  let dataLength: number | undefined;
  const riffEnd = Math.min(bytes.length, bytes.readUInt32LE(4) + 8);
  for (let offset = 12; offset + 8 <= riffEnd;) {
    const tag = bytes.toString("ascii", offset, offset + 4);
    const size = bytes.readUInt32LE(offset + 4);
    const body = offset + 8;
    if (body + size > riffEnd) break;
    if (tag === "fmt " && size >= 16) byteRate = bytes.readUInt32LE(body + 8);
    if (tag === "data") dataLength = size;
    if (byteRate && dataLength !== undefined)
      return (1000 * dataLength) / byteRate;
    offset = body + size + (size & 1);
  }
  return undefined;
}

const mpeg1Bitrates = [
  0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320,
];
const mpeg2Bitrates = [
  0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160,
];
const mpeg1SampleRates = [44100, 48000, 32000];

function mp3Frame(bytes: Buffer, offset: number) {
  if (offset + 4 > bytes.length || bytes[offset] !== 0xff) return undefined;
  const flags = bytes[offset + 1]!;
  const version = (flags >> 3) & 3;
  const layer = (flags >> 1) & 3;
  const rate = bytes[offset + 2]!;
  const bitrateIndex = rate >> 4;
  const sampleRateBase = mpeg1SampleRates[(rate >> 2) & 3];
  if (
    (flags & 0xe0) !== 0xe0 ||
    version === 1 ||
    layer !== 1 ||
    bitrateIndex === 15 ||
    sampleRateBase === undefined
  )
    return undefined;
  const sampleRate =
    sampleRateBase / (version === 3 ? 1 : version === 2 ? 2 : 4);
  const samples = version === 3 ? 1152 : 576;
  const bitrate = (version === 3 ? mpeg1Bitrates : mpeg2Bitrates)[
    bitrateIndex
  ]!;
  // Free-format frames still have a valid sync header, but no declared frame length.
  const length =
    bitrate === 0
      ? 0
      : Math.floor((samples * bitrate * 125) / sampleRate) + ((rate >> 1) & 1);
  return { length, duration: (1000 * samples) / sampleRate };
}

function id3End(bytes: Buffer): number | undefined {
  if (
    bytes.length < 10 ||
    !bytes.subarray(0, 3).equals(id3Magic) ||
    ![2, 3, 4].includes(bytes[3]!) ||
    bytes[4] === 0xff
  )
    return undefined;
  const size = bytes.subarray(6, 10);
  if (size.some((byte) => byte >= 128)) return undefined;
  const footer = bytes[3] === 4 && (bytes[5]! & 0x10) !== 0 ? 10 : 0;
  return 10 + size.reduce((value, byte) => (value << 7) + byte, 0) + footer;
}

const id3Magic = Buffer.from("ID3");

function mp3Duration(bytes: Buffer, start: number): number | undefined {
  let duration = 0;
  for (let offset = start; offset < bytes.length;) {
    const frame = mp3Frame(bytes, offset);
    if (
      frame === undefined ||
      frame.length === 0 ||
      offset + frame.length > bytes.length
    )
      break;
    const sideInfoSize =
      (bytes[offset + 1]! & 0x08) !== 0
        ? (bytes[offset + 3]! & 0xc0) === 0xc0
          ? 17
          : 32
        : (bytes[offset + 3]! & 0xc0) === 0xc0
          ? 9
          : 17;
    const hasCrc = (bytes[offset + 1]! & 1) === 0;
    const xing = offset + 4 + sideInfoSize + (hasCrc ? 2 : 0);
    // A Xing/Info frame describes the number of audio frames without counting itself.
    if (offset === start && xing + 12 <= offset + frame.length) {
      const tag = bytes.toString("ascii", xing, xing + 4);
      if (
        (tag === "Xing" || tag === "Info") &&
        (bytes.readUInt32BE(xing + 4) & 1) !== 0
      ) {
        const count = bytes.readUInt32BE(xing + 8);
        if (count > 0) return count * frame.duration;
      }
    }
    duration += frame.duration;
    offset += frame.length;
  }
  return duration > 0 ? duration : undefined;
}

export function detectAudio(bytes: Uint8Array): MediaFormat | undefined {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (
    data.length >= 12 &&
    data.toString("latin1", 0, 4) === "RIFF" &&
    data.toString("latin1", 8, 12) === "WAVE"
  ) {
    const duration = waveDuration(data);
    return { ...formats.wav, ...(duration === undefined ? {} : { duration }) };
  }

  const tagEnd = id3End(data);
  if (tagEnd !== undefined || mp3Frame(data, 0) !== undefined) {
    const duration = mp3Duration(data, tagEnd ?? 0);
    return { ...formats.mp3, ...(duration === undefined ? {} : { duration }) };
  }

  const bmff = readBmffMetadata(bytes);
  if (
    bmff !== undefined &&
    bmff.brands[0] !== "qt  " &&
    (bmff.brands.includes("M4A ") || hasBmffAudioOnlyTracks(bytes))
  ) {
    const { duration } = bmff;
    return { ...formats.m4a, ...(duration === undefined ? {} : { duration }) };
  }
  return undefined;
}

let poster: ReturnType<typeof readImageBytes> | undefined;

export function defaultAudioPoster() {
  poster ??= readImageBytes(
    renderMediaPoster(40, 40, (x, y) => {
      const dy = Math.abs(y - 19.5);
      const speaker =
        (x >= 8 && x <= 13 && dy <= 5) || (x >= 13 && x <= 20 && dy <= x - 7);
      const radius = Math.hypot(x - 18, dy);
      const waves =
        x >= 22 &&
        dy < x - 17 &&
        ((radius >= 8 && radius <= 10) || (radius >= 13 && radius <= 15));
      return speaker || waves ? [255, 255, 255] : [26, 36, 53];
    }),
  );
  return poster;
}
