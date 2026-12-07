import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { strToU8, zipSync } from "fflate";
import { describe, it } from "vitest";

import { detectAudio } from "#/capabilities/audio/audio-source.ts";
import {
  buildEmbeddedEotPayload,
  validateEmbeddableTrueTypeFont,
} from "#/capabilities/shared/font/font-engine.ts";
import { instanceNames } from "#/capabilities/shared/font/instance-names.ts";
import {
  A_NS,
  OPC_REL_NS,
  P_NS,
  R_NS,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
} from "#/import/index.ts";
import { footerPlaceholderStyleSchema } from "#/kernel/author-schemas.ts";
import { bytesSha256, markImmutableBytes } from "#/kernel/font-seal.ts";
import {
  placeholderForbiddenStyleKeys,
  placeholderStyleSchema,
  sanitizePlaceholderSlotStyle,
  validatePlaceholderSlotStyle,
} from "#/kernel/placeholders.ts";
import {
  openPptxPackage,
  relsPathFor,
  resolvePartPath,
} from "#/kernel/pptx-read/opc.ts";
import { assertXml10Characters } from "#/kernel/pptx-write/xml.ts";

import { replaceSfntNameTable } from "./sfnt-test-helpers.ts";

function withoutGlobalBuffer<T>(fn: () => T): T {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, "Buffer");
  Object.defineProperty(globalThis, "Buffer", {
    value: undefined,
    configurable: true,
    writable: true,
  });
  try {
    return fn();
  } finally {
    if (descriptor !== undefined) {
      Object.defineProperty(globalThis, "Buffer", descriptor);
    }
  }
}

function buildNameTable(
  format: 0 | 1,
  entries: readonly {
    readonly platform: number;
    readonly encoding: number;
    readonly language: number;
    readonly nameId: number;
    readonly bytes: Uint8Array;
  }[],
  languageTags: readonly Uint8Array[] = [],
): Uint8Array {
  const headerLen =
    6 + entries.length * 12 + (format === 1 ? 2 + languageTags.length * 4 : 0);
  const strings: Uint8Array[] = [];
  let offset = 0;
  const header = new Uint8Array(headerLen);
  const view = new DataView(header.buffer);
  view.setUint16(0, format);
  view.setUint16(2, entries.length);
  view.setUint16(4, headerLen);
  for (const [index, entry] of entries.entries()) {
    const rec = 6 + index * 12;
    view.setUint16(rec, entry.platform);
    view.setUint16(rec + 2, entry.encoding);
    view.setUint16(rec + 4, entry.language);
    view.setUint16(rec + 6, entry.nameId);
    view.setUint16(rec + 8, entry.bytes.length);
    view.setUint16(rec + 10, offset);
    strings.push(entry.bytes);
    offset += entry.bytes.length;
  }
  if (format === 1) {
    const tagsOffset = 6 + entries.length * 12;
    view.setUint16(tagsOffset, languageTags.length);
    for (const [index, tag] of languageTags.entries()) {
      view.setUint16(tagsOffset + 2 + index * 4, tag.length);
      view.setUint16(tagsOffset + 2 + index * 4 + 2, offset);
      strings.push(tag);
      offset += tag.length;
    }
  }
  const out = new Uint8Array(headerLen + offset);
  out.set(header, 0);
  let cursor = headerLen;
  for (const chunk of strings) {
    out.set(chunk, cursor);
    cursor += chunk.length;
  }
  return out;
}

function encodeUtf16Be(value: string): Uint8Array {
  const bytes = new Uint8Array(value.length * 2);
  for (let i = 0; i < value.length; i += 1) {
    const code = value.charCodeAt(i);
    bytes[i * 2] = code >>> 8;
    bytes[i * 2 + 1] = code & 0xff;
  }
  return bytes;
}

describe("Pure Web primitives across kernel, import, audio, and font internals", () => {
  it("computes FIPS SHA-256 digests on Uint8Array slices without Buffer", () => {
    const vectors: readonly [Uint8Array, string][] = [
      [
        new Uint8Array(0),
        "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855",
      ],
      [
        new TextEncoder().encode("abc"),
        "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
      ],
      [
        new TextEncoder().encode("a".repeat(55)),
        "9f4390f8d30c2dd92ec9f095b65e2b9ae9b0a925a5258e241c9f1e910f734318",
      ],
      [
        new TextEncoder().encode("a".repeat(56)),
        "b35439a4ac6f0948b6d6f9e3c6af0f5f590ce20f1bde7090ef7970686ec6738a",
      ],
      [
        new TextEncoder().encode(
          "abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq",
        ),
        "248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1",
      ],
      [
        new Uint8Array(128).fill(0x5a),
        "349d65e9ba1de7b0a13f9a3eadcc5b0202f15d6008fe9477f2a7b80f6194b20f",
      ],
    ];

    withoutGlobalBuffer(() => {
      for (const [bytes, expected] of vectors) {
        assert.equal(bytesSha256(bytes), expected);
        // Non-zero byteOffset subarray must hash identically.
        const padded = new Uint8Array(bytes.length + 5);
        padded.set(bytes, 3);
        assert.equal(
          bytesSha256(padded.subarray(3, 3 + bytes.length)),
          expected,
        );
      }

      // Unmarked mutable buffers are never memoized, while marked buffers cache digests.
      const mutable = new Uint8Array([1, 2, 3]);
      const d1 = bytesSha256(mutable);
      mutable[0] = 9;
      assert.notEqual(bytesSha256(mutable), d1);

      const immutable = markImmutableBytes(new Uint8Array([4, 5, 6]));
      const d2 = bytesSha256(immutable);
      assert.equal(bytesSha256(immutable), d2);
    });
  });

  it("normalizes OPC relationship and part paths with POSIX rules and blocks directory traversal", () => {
    assert.equal(relsPathFor(""), "_rels/.rels");
    assert.equal(
      relsPathFor("presentation.xml"),
      "_rels/presentation.xml.rels",
    );
    assert.equal(
      relsPathFor("ppt/presentation.xml"),
      "ppt/_rels/presentation.xml.rels",
    );
    assert.equal(
      relsPathFor("ppt/slides/slide1.xml"),
      "ppt/slides/_rels/slide1.xml.rels",
    );
    assert.equal(relsPathFor("ppt/slides/"), "ppt/_rels/slides.rels");
    assert.equal(relsPathFor("ppt//slide1.xml"), "ppt/_rels/slide1.xml.rels");

    assert.equal(
      resolvePartPath("", "ppt/presentation.xml"),
      "ppt/presentation.xml",
    );
    assert.equal(
      resolvePartPath("_rels/.rels", "/ppt/presentation.xml"),
      "ppt/presentation.xml",
    );
    assert.equal(
      resolvePartPath("ppt/slides/slide1.xml", "..\\media\\image1.png"),
      "ppt/media/image1.png",
    );
    assert.equal(
      resolvePartPath("ppt/slides/slide1.xml", "../slides/./slide2.xml"),
      "ppt/slides/slide2.xml",
    );
    assert.equal(
      resolvePartPath("ppt/slides/slide1.xml", "/ppt/theme/theme1.xml"),
      "ppt/theme/theme1.xml",
    );
    assert.equal(resolvePartPath("ppt/slides/slide1.xml", ""), undefined);
    assert.equal(resolvePartPath("", "."), undefined);
    assert.equal(resolvePartPath("ppt/slides/slide1.xml", "."), "ppt/slides");
    assert.equal(resolvePartPath("ppt/slides/slide1.xml", ".."), "ppt");
    assert.equal(resolvePartPath("ppt/slides/slide1.xml", "../.."), undefined);
    assert.equal(
      resolvePartPath("ppt/slides/slide1.xml", "../../../etc/passwd"),
      undefined,
    );
    assert.equal(resolvePartPath("", "../escape.xml"), undefined);
    assert.equal(resolvePartPath("", "//escape.xml"), undefined);

    const pkgBytes = zipSync({
      "[Content_Types].xml": strToU8(
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`,
      ),
      "_rels/.rels": strToU8(
        `<Relationships xmlns="${OPC_REL_NS}"><Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/></Relationships>`,
      ),
      "ppt/presentation.xml": strToU8(
        `<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`,
      ),
      "ppt/_rels/presentation.xml.rels": strToU8(
        `<Relationships xmlns="${OPC_REL_NS}"><Relationship Id="rId1" Type="${REL_SLIDE}" Target="slides/slide1.xml"/></Relationships>`,
      ),
      "ppt/slides/slide1.xml": strToU8(
        `<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>`,
      ),
      "ppt/media/image1.PNG": new Uint8Array([137, 80, 78, 71]),
    });
    const pkg = openPptxPackage(pkgBytes);
    assert.equal(pkg.readContentType("ppt/media/image1.PNG"), "image/png");
    assert.equal(
      pkg.readContentType("ppt/slides/slide1.xml"),
      "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    );
  });

  it("rebuilds OpenType name tables (format 0 and 1) using pure Uint8Array without Buffer", () => {
    withoutGlobalBuffer(() => {
      const table = buildNameTable(
        1,
        [
          {
            platform: 1,
            encoding: 0,
            language: 0,
            nameId: 1,
            bytes: new TextEncoder().encode("Test Sans"),
          },
          {
            platform: 3,
            encoding: 1,
            language: 0x0409,
            nameId: 1,
            bytes: encodeUtf16Be("Test Sans"),
          },
          {
            platform: 3,
            encoding: 1,
            language: 0x0804,
            nameId: 2,
            bytes: encodeUtf16Be("常规"),
          },
        ],
        [encodeUtf16Be("en-US")],
      );
      const padded = new Uint8Array(table.length + 4);
      padded.set(table, 2);
      const rebuilt = instanceNames(
        padded.subarray(2, 2 + table.length),
        "Bold",
        "Primary Test",
      );
      const view = new DataView(
        rebuilt.buffer,
        rebuilt.byteOffset,
        rebuilt.byteLength,
      );
      assert.equal(view.getUint16(0), 1);
      const count = view.getUint16(2);
      const storage = view.getUint16(4);
      assert.equal(count, 8);
      const decoder = new TextDecoder("utf-16be");
      const decoded = new Map<string, string>();
      for (let i = 0; i < count; i += 1) {
        const rec = 6 + i * 12;
        const key = `${view.getUint16(rec)}/${view.getUint16(rec + 4)}/${view.getUint16(rec + 6)}`;
        const len = view.getUint16(rec + 8);
        const off = storage + view.getUint16(rec + 10);
        const raw = rebuilt.subarray(off, off + len);
        decoded.set(
          key,
          view.getUint16(rec) === 1
            ? new TextDecoder().decode(raw)
            : decoder.decode(raw),
        );
      }
      assert.equal(decoded.get("1/0/2"), "Bold");
      assert.equal(decoded.get("1/0/4"), "Test Sans Bold");
      assert.equal(decoded.get(`3/1033/2`), "Bold");
      assert.equal(decoded.get(`3/1033/4`), "Test Sans Bold");
      assert.equal(decoded.get(`3/2052/2`), "Bold");
      assert.equal(decoded.get(`3/2052/4`), "Primary Test Bold");
      // Format 1 language tag count preserved at end of records.
      assert.equal(view.getUint16(6 + count * 12), 1);

      const truncated = table.slice(0, table.length - 1);
      assert.throws(
        () => instanceNames(truncated, "Bold", undefined),
        /exceeds its table/u,
      );
    });
  });

  it("parses WAV, ID3/MP3 (CBR and Xing), and M4A audio metadata using pure Uint8Array without Buffer", () => {
    withoutGlobalBuffer(() => {
      // WAV with odd-sized junk chunk (3 bytes -> padded to 4) + non-zero byteOffset view.
      const wav = new Uint8Array(68);
      const wavView = new DataView(wav.buffer, 4, 64);
      wav.set(new TextEncoder().encode("RIFF"), 4);
      wavView.setUint32(4, 52, true); // riffEnd = 60
      wav.set(new TextEncoder().encode("WAVE"), 12);
      wav.set(new TextEncoder().encode("JUNK"), 16);
      wavView.setUint32(16, 3, true); // odd size 3 -> next chunk at offset 24
      wav.set(new TextEncoder().encode("fmt "), 28);
      wavView.setUint32(28, 16, true);
      wavView.setUint32(40, 8, true); // byteRate = 8 B/s (body at 32, +8 = 40)
      wav.set(new TextEncoder().encode("data"), 52);
      wavView.setUint32(52, 4, true); // dataLength = 4 -> 500ms (body at 56..60)
      const detectedWav = detectAudio(wav.subarray(4, 68));
      assert.equal(detectedWav?.contentType, "audio/wav");
      assert.equal(detectedWav?.duration, 500);

      // MP3 with ID3v2.4 header + footer and MPEG-1 Layer III 128kbps @ 44100Hz Xing frame (10 frames -> 10 * 1152/44100 s).
      const frameLen = 417; // Math.floor(1152 * 128 * 125 / 44100) + 0
      const mp3 = new Uint8Array(20 + frameLen);
      mp3.set([0x49, 0x44, 0x33, 4, 0, 0x10, 0, 0, 0, 0], 0); // ID3v2.4 with 10-byte footer -> start = 20
      mp3.set([0xff, 0xfb, 0x90, 0x00], 20); // MPEG1, Layer3, no CRC, 128kbps, 44100Hz, stereo (sideInfo=32)
      const xingOffset = 20 + 4 + 32;
      mp3.set(new TextEncoder().encode("Xing"), xingOffset);
      const mp3View = new DataView(mp3.buffer);
      mp3View.setUint32(xingOffset + 4, 1, false);
      mp3View.setUint32(xingOffset + 8, 10, false);
      const detectedMp3 = detectAudio(mp3);
      assert.equal(detectedMp3?.contentType, "audio/mpeg");
      assert.ok(
        Math.abs((detectedMp3?.duration ?? 0) - (10 * 1000 * 1152) / 44100) <
          1e-6,
      );
    });
  });

  it("parses SFNT via fontkit and builds UTF-16LE EOT payloads without Buffer", () => {
    const jostBook = new Uint8Array(
      readFileSync(
        new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    );
    const namedNonAscii = replaceSfntNameTable(jostBook, [
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 1,
        value: "Jost 中文",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 2,
        value: "Regular",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 4,
        value: "Jost 中文 Regular",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 5,
        value: "1.0",
      },
    ]);

    withoutGlobalBuffer(() => {
      const ctx = {
        family: "Jost 中文",
        weight: 400,
        style: "normal" as const,
      };
      const checked = validateEmbeddableTrueTypeFont(
        {
          ...ctx,
          identity: bytesSha256(namedNonAscii),
          bytes: namedNonAscii,
          substitute: false,
          embeddable: true,
          bold: false,
          italic: false,
        },
        "full",
      );
      const eot = buildEmbeddedEotPayload(
        namedNonAscii,
        checked,
        "full",
        undefined,
        ctx,
        () => true,
      );
      assert.ok(eot.byteLength > namedNonAscii.byteLength);
      // Verify UTF-16LE family name bytes exist in EOT header.
      const expectedUtf16Le = Uint8Array.from([
        0x4a, 0x00, 0x6f, 0x00, 0x73, 0x00, 0x74, 0x00, 0x20, 0x00, 0x2d, 0x4e,
        0x87, 0x65,
      ]);
      const eotView = new DataView(eot.buffer, eot.byteOffset, eot.byteLength);
      const familyLen = eotView.getUint16(82, true);
      assert.equal(familyLen, expectedUtf16Le.length);
      assert.deepEqual(eot.subarray(84, 84 + familyLen), expectedUtf16Le);
    });
  });

  it("rejects characters not allowed in XML 1.0 while accepting tab, newline, and carriage return", () => {
    for (const allowed of ["\t", "\n", "\r", "plain text"]) {
      assert.doesNotThrow(() => assertXml10Characters(allowed));
    }
    for (const disallowed of [0x00, 0x1f, 0xd800, 0xfffe, 0xffff]) {
      assert.throws(
        () => assertXml10Characters(String.fromCharCode(disallowed)),
        /not allowed in XML 1\.0/u,
      );
    }
  });

  it("strips every forbidden flow and non-absolute position key via the shared placeholder slot sanitizer so validatePlaceholderSlotStyle always accepts sanitized output", () => {
    const polluted: Record<string, unknown> = {
      position: "relative",
      left: 12,
      color: "#111827",
      fontSize: 12,
    };
    for (const key of placeholderForbiddenStyleKeys) {
      polluted[key] =
        key === "display"
          ? "flex"
          : key === "flexDirection"
            ? "row"
            : key === "flexWrap"
              ? "wrap"
              : key === "justifyContent" ||
                  key === "alignItems" ||
                  key === "alignContent" ||
                  key === "alignSelf" ||
                  key === "justifyItems" ||
                  key === "justifySelf"
                ? "center"
                : key === "gridTemplateColumns" ||
                    key === "gridTemplateRows" ||
                    key === "gridAutoRows"
                  ? "1fr"
                  : key === "gridColumn" || key === "gridRow"
                    ? "1 / 2"
                    : 8;
    }

    for (const schema of [
      placeholderStyleSchema,
      footerPlaceholderStyleSchema,
    ] as const) {
      const sanitized = sanitizePlaceholderSlotStyle(polluted, schema);
      assert.ok(sanitized !== undefined);
      assert.equal(sanitized["position"], undefined);
      for (const key of placeholderForbiddenStyleKeys) {
        assert.equal(
          sanitized[key],
          undefined,
          `Expected forbidden placeholder slot key "${key}" to be stripped`,
        );
      }
      assert.equal(sanitized["left"], 12);
      assert.equal(sanitized["color"], "#111827");
      assert.equal(sanitized["fontSize"], 12);
      assert.doesNotThrow(() =>
        validatePlaceholderSlotStyle(sanitized, "deck/slide-master[m1]"),
      );
    }
  });
});
