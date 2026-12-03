const base64Alphabet =
  "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

const base64Lookup = (() => {
  const table = new Int16Array(256).fill(-1);
  for (let i = 0; i < base64Alphabet.length; i += 1) {
    table[base64Alphabet.charCodeAt(i)] = i;
  }
  return table;
})();

/** Encodes raw bytes to standard Base64 without relying on Node `Buffer` or stack-bound spreads. */
export function bytesToBase64(bytes: Uint8Array): string {
  if (bytes.byteLength === 0) return "";
  const chunks: string[] = [];
  const length = bytes.byteLength;
  const fullTriplesEnd = length - (length % 3);
  // Process in bounded string batches to keep intermediate concatenation linear.
  const batchChars: string[] = [];
  for (let i = 0; i < fullTriplesEnd; i += 3) {
    const triple = (bytes[i]! << 16) | (bytes[i + 1]! << 8) | bytes[i + 2]!;
    batchChars.push(
      base64Alphabet[(triple >>> 18) & 0x3f]! +
        base64Alphabet[(triple >>> 12) & 0x3f]! +
        base64Alphabet[(triple >>> 6) & 0x3f]! +
        base64Alphabet[triple & 0x3f]!,
    );
    if (batchChars.length === 1024) {
      chunks.push(batchChars.join(""));
      batchChars.length = 0;
    }
  }
  if (batchChars.length > 0) {
    chunks.push(batchChars.join(""));
  }
  const remainder = length - fullTriplesEnd;
  if (remainder === 1) {
    const b0 = bytes[fullTriplesEnd]!;
    chunks.push(
      base64Alphabet[b0 >>> 2]! + base64Alphabet[(b0 & 0x03) << 4]! + "==",
    );
  } else if (remainder === 2) {
    const b0 = bytes[fullTriplesEnd]!;
    const b1 = bytes[fullTriplesEnd + 1]!;
    chunks.push(
      base64Alphabet[b0 >>> 2]! +
        base64Alphabet[((b0 & 0x03) << 4) | (b1 >>> 4)]! +
        base64Alphabet[(b1 & 0x0f) << 2]! +
        "=",
    );
  }
  return chunks.join("");
}

/** Decodes a standard Base64 string (with or without ASCII whitespace) into a `Uint8Array`. */
export function base64ToBytes(base64: string): Uint8Array {
  const clean = base64.replace(/[\r\n\t ]+/gu, "");
  if (clean.length === 0) return new Uint8Array(0);
  if (clean.length % 4 !== 0) {
    throw new RangeError("Invalid Base64 string length");
  }
  const padding = clean.endsWith("==") ? 2 : clean.endsWith("=") ? 1 : 0;
  const outputLength = (clean.length / 4) * 3 - padding;
  const output = new Uint8Array(outputLength);
  const quadLimit = padding > 0 ? clean.length - 4 : clean.length;
  let outOffset = 0;
  for (let i = 0; i < quadLimit; i += 4) {
    const c0 = base64Lookup[clean.charCodeAt(i)] ?? -1;
    const c1 = base64Lookup[clean.charCodeAt(i + 1)] ?? -1;
    const c2 = base64Lookup[clean.charCodeAt(i + 2)] ?? -1;
    const c3 = base64Lookup[clean.charCodeAt(i + 3)] ?? -1;
    if ((c0 | c1 | c2 | c3) < 0) {
      throw new RangeError("Invalid Base64 character");
    }
    const triple = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3;
    output[outOffset] = (triple >>> 16) & 0xff;
    output[outOffset + 1] = (triple >>> 8) & 0xff;
    output[outOffset + 2] = triple & 0xff;
    outOffset += 3;
  }
  if (padding > 0) {
    const i = quadLimit;
    const c0 = base64Lookup[clean.charCodeAt(i)] ?? -1;
    const c1 = base64Lookup[clean.charCodeAt(i + 1)] ?? -1;
    if ((c0 | c1) < 0) {
      throw new RangeError("Invalid Base64 character");
    }
    if (padding === 2) {
      output[outOffset] = ((c0 << 2) | (c1 >>> 4)) & 0xff;
    } else {
      const c2 = base64Lookup[clean.charCodeAt(i + 2)] ?? -1;
      if (c2 < 0) {
        throw new RangeError("Invalid Base64 character");
      }
      const triple = (c0 << 12) | (c1 << 6) | c2;
      output[outOffset] = (triple >>> 10) & 0xff;
      output[outOffset + 1] = (triple >>> 2) & 0xff;
    }
  }
  return output;
}
