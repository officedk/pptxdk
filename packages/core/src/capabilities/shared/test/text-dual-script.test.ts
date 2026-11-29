import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";
import { describe, it } from "vitest";

import { createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  box,
  cell,
  chart,
  deck,
  defineSlideLayout,
  font,
  fromFontCollection,
  notes,
  paragraph,
  row,
  shape,
  slide,
  slideLayout,
  slideMaster,
  span,
  table,
  text,
} from "#/document/document.ts";
import { createResolver } from "#/document/stages.ts";
import { emit } from "#/emit/index.ts";
import { createImporter } from "#/import/index.ts";
import { isFont } from "#/kernel/capability.ts";
import { BuildError, defineTheme, type Theme } from "#/kernel/index.ts";

import {
  buildTestTtc,
  patchSfntOs2AndPost,
  replaceSfntNameTable,
} from "../../../../test/sfnt-test-helpers.ts";

const jostBookBytes = new Uint8Array(
  readFileSync(
    new URL("../../../../test/assets/fonts/Jost-400-Book.ttf", import.meta.url),
  ),
);
const jostBoldBytes = new Uint8Array(
  readFileSync(
    new URL("../../../../test/assets/fonts/Jost-700-Bold.ttf", import.meta.url),
  ),
);
const notoScWoff2Bytes = new Uint8Array(
  readFileSync(
    new URL(
      "../../../../test/assets/fonts/NotoSansSC-Regular.woff2",
      import.meta.url,
    ),
  ),
);

function createSyntheticCjkTtf(
  familyName: string,
  codePoints: readonly number[],
  options?: {
    readonly weightClass?: number;
    readonly bold?: boolean;
    readonly advanceWidth?: number;
  },
): Uint8Array {
  const named = replaceSfntNameTable(jostBookBytes, [
    {
      platformID: 3,
      encodingID: 1,
      languageID: 0x0409,
      nameID: 1,
      value: familyName,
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
      value: `${familyName} Regular`,
    },
    {
      platformID: 3,
      encodingID: 1,
      languageID: 0x0409,
      nameID: 5,
      value: "1.0",
    },
    {
      platformID: 3,
      encodingID: 1,
      languageID: 0x0409,
      nameID: 6,
      value: familyName.replace(/\s+/gu, ""),
    },
  ]);
  const view = new DataView(named.buffer, named.byteOffset, named.byteLength);
  const sfntVersion = view.getUint32(0);
  const numTables = view.getUint16(4);
  const tables = new Map<string, Uint8Array>();
  for (let i = 0; i < numTables; i += 1) {
    const rec = 12 + i * 16;
    const tag = String.fromCharCode(...named.subarray(rec, rec + 4));
    const offset = view.getUint32(rec + 8);
    const length = view.getUint32(rec + 12);
    tables.set(tag, named.slice(offset, offset + length));
  }

  // Build a minimal cmap format 4 mapping each requested code point to glyph ID 5 (non-.notdef).
  const sortedCps = [...new Set(codePoints)].toSorted((a, b) => a - b);
  const segCount = sortedCps.length + 1;
  const segCountX2 = segCount * 2;
  const subtableLen = 16 + segCount * 8;
  const cmap = new Uint8Array(12 + subtableLen);
  const cmapView = new DataView(cmap.buffer);
  cmapView.setUint16(0, 0);
  cmapView.setUint16(2, 1);
  cmapView.setUint16(4, 3);
  cmapView.setUint16(6, 1);
  cmapView.setUint32(8, 12);
  cmapView.setUint16(12, 4);
  cmapView.setUint16(14, subtableLen);
  cmapView.setUint16(16, 0);
  cmapView.setUint16(18, segCountX2);
  const entrySelector = Math.floor(Math.log2(segCount));
  const searchRange = (1 << entrySelector) * 2;
  cmapView.setUint16(20, searchRange);
  cmapView.setUint16(22, entrySelector);
  cmapView.setUint16(24, segCountX2 - searchRange);
  for (let i = 0; i < sortedCps.length; i += 1) {
    const cp = sortedCps[i]!;
    cmapView.setUint16(26 + i * 2, cp); // endCode
    cmapView.setUint16(26 + segCount * 2 + 2 + i * 2, cp); // startCode
    cmapView.setInt16(26 + segCount * 4 + 2 + i * 2, (5 - cp) & 0xffff); // idDelta -> gid 5
    cmapView.setUint16(26 + segCount * 6 + 2 + i * 2, 0);
  }
  cmapView.setUint16(26 + sortedCps.length * 2, 0xffff);
  cmapView.setUint16(26 + segCount * 2 + 2 + sortedCps.length * 2, 0xffff);
  cmapView.setInt16(26 + segCount * 4 + 2 + sortedCps.length * 2, 1);
  tables.set("cmap", cmap);

  if (options?.advanceWidth !== undefined) {
    const hmtx = new Uint8Array(tables.get("hmtx")!);
    new DataView(hmtx.buffer).setUint16(5 * 4, options.advanceWidth);
    tables.set("hmtx", hmtx);
    tables.delete("GPOS");
    tables.delete("GSUB");
    tables.delete("GDEF");
  }

  const sortedTables = [...tables.entries()].toSorted(([a], [b]) =>
    a < b ? -1 : a > b ? 1 : 0,
  );
  const headerSize = 12 + sortedTables.length * 16;
  let totalSize = headerSize;
  for (const [, data] of sortedTables) {
    totalSize += Math.ceil(data.byteLength / 4) * 4;
  }
  const out = new Uint8Array(totalSize);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, sfntVersion);
  outView.setUint16(4, sortedTables.length);
  const es = Math.floor(Math.log2(sortedTables.length));
  const sr = (1 << es) * 16;
  outView.setUint16(6, sr);
  outView.setUint16(8, es);
  outView.setUint16(10, sortedTables.length * 16 - sr);
  const sum = (buf: Uint8Array): number => {
    const padded = Math.ceil(buf.byteLength / 4) * 4;
    const bv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    let acc = 0;
    for (let o = 0; o < padded; o += 4) {
      if (o + 4 <= buf.byteLength) {
        acc = (acc + bv.getUint32(o)) >>> 0;
      } else {
        let w = 0;
        for (let b = 0; b < 4; b += 1) {
          w = (w << 8) | (o + b < buf.byteLength ? buf[o + b]! : 0);
        }
        acc = (acc + (w >>> 0)) >>> 0;
      }
    }
    return acc >>> 0;
  };
  let dataOff = headerSize;
  let headOff = 0;
  for (let i = 0; i < sortedTables.length; i += 1) {
    const [tag, raw] = sortedTables[i]!;
    const data = tag === "head" ? new Uint8Array(raw) : raw;
    if (tag === "head") {
      new DataView(data.buffer).setUint32(8, 0);
      headOff = dataOff;
    }
    out.set(data, dataOff);
    const rec = 12 + i * 16;
    for (let k = 0; k < 4; k += 1) out[rec + k] = tag.charCodeAt(k);
    outView.setUint32(rec + 4, sum(data));
    outView.setUint32(rec + 8, dataOff);
    outView.setUint32(rec + 12, data.byteLength);
    dataOff += Math.ceil(data.byteLength / 4) * 4;
  }
  outView.setUint32(headOff + 8, (0xb1b0afba - sum(out)) >>> 0);
  if (options?.weightClass !== undefined || options?.bold !== undefined) {
    return patchSfntOs2AndPost(out, {
      ...(options.weightClass === undefined
        ? {}
        : { weightClass: options.weightClass }),
      ...(options.bold === undefined ? {} : { bold: options.bold }),
    });
  }
  return out;
}

const resolveText = createResolver(documentCapabilities);

describe("Orthogonal dual-script font resolution, segmentation, and emission", () => {
  it("segments mixed Latin/CJK/Kana/Hangul/fullwidth runs across theme slots and orthogonal Span overrides without false missing-glyph errors", async () => {
    const jostRegular = font("Jost*", [{ weight: 400, data: jostBookBytes }]);
    const jostBold = font("Jost*", [{ weight: 700, data: jostBoldBytes }]);
    const jostSpan = font("Jost Span", [{ weight: 400, data: jostBookBytes }], {
      substitute: true,
    });
    const notoEa = font(
      "Noto Sans CJK SC",
      [{ weight: 400, data: notoScWoff2Bytes }],
      { substitute: true },
    );

    const dualTheme = defineTheme({
      name: "Dual",
      fonts: {
        major: jostBold,
        minor: jostRegular,
        majorEastAsian: notoEa,
        minorEastAsian: notoEa,
      },
    });

    const doc = deck({
      width: 640,
      height: 360,
      theme: dualTheme,
    }).append(
      slide({ id: "s1" }).append(
        text(
          [
            paragraph([
              "   Hello 世界 あいう 한국，",
              span("Code 注释", { style: { fontFamily: jostSpan } }),
            ]),
          ],
          {
            id: "mixed",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 500,
              height: "auto",
              fontSize: 20,
            },
          },
        ),
        text("Only ASCII", {
          id: "latin-only",
          style: {
            position: "absolute",
            left: 20,
            top: 100,
            width: 300,
            height: "auto",
            fontFamily: jostRegular,
            eastAsianFontFamily: "Missing EA Family",
          },
        }),
        text("中文日本語", {
          id: "ea-only",
          style: {
            position: "absolute",
            left: 20,
            top: 160,
            width: 300,
            height: "auto",
            fontFamily: "Missing Latin Family",
            eastAsianFontFamily: notoEa,
          },
        }),
      ),
    );

    const resolution = await resolveText(doc);
    assert.equal(
      resolution.slide("s1").get("mixed").textMetrics?.status,
      "measured",
    );
    assert.equal(
      resolution.slide("s1").get("latin-only").textMetrics?.status,
      "measured",
    );
    assert.equal(
      resolution.slide("s1").get("ea-only").textMetrics?.status,
      "measured",
    );

    // Verify independent FontUsage: Missing EA/Latin families were never touched when unused
    const usedFamilies = new Set(resolution.report.fonts.map((f) => f.family));
    assert.equal(usedFamilies.has("Missing EA Family"), false);
    assert.equal(usedFamilies.has("Missing Latin Family"), false);
    assert.equal(usedFamilies.has("Jost*"), true);
    assert.equal(usedFamilies.has("Jost Span"), true);
    assert.equal(usedFamilies.has("Noto Sans CJK SC"), true);
  });

  it("preserves inherited eastAsianFontFamily when overriding fontFamily in Box/P/Span and supports subset embedding across both scripts", async () => {
    const latinFont = font("Jost*", [{ weight: 400, data: jostBookBytes }]);
    const cjkTtfBytes = createSyntheticCjkTtf(
      "Synthetic CJK",
      [0x4e2d, 0x6587],
    );
    const cjkFont = font("Synthetic CJK", [{ weight: 400, data: cjkTtfBytes }]);

    const doc = deck({
      width: 640,
      height: 360,
      theme: defineTheme({
        fonts: {
          major: latinFont,
          minor: latinFont,
          majorEastAsian: cjkFont,
          minorEastAsian: cjkFont,
        },
      }),
    }).append(
      slide({ id: "s1" }).append(
        box({
          id: "container",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 400,
            height: 200,
            eastAsianFontFamily: cjkFont,
          },
        }).append(
          text(
            [
              paragraph([
                span("Hello 中文", { style: { fontFamily: latinFont } }),
              ]),
            ],
            {
              id: "inner",
              style: { width: 300, height: "auto" },
            },
          ),
        ),
        shape("Shape 中文", {
          id: "shp",
          style: {
            position: "absolute",
            left: 20,
            top: 240,
            width: 200,
            height: 60,
            fontFamily: latinFont,
            eastAsianFontFamily: cjkFont,
          },
        }),
        table({
          id: "tbl",
          columns: [120],
          style: {
            position: "absolute",
            left: 240,
            top: 240,
            width: 120,
            fontFamily: latinFont,
            eastAsianFontFamily: cjkFont,
          },
        }).append(row().append(cell("Cell 中文"))),
        notes([paragraph("Notes 中文")], {
          style: {
            fontFamily: latinFont,
            eastAsianFontFamily: cjkFont,
          },
        }),
        chart({
          id: "cht",
          style: {
            position: "absolute",
            left: 380,
            top: 240,
            width: 220,
            height: 100,
            fontFamily: latinFont,
            eastAsianFontFamily: cjkFont,
          },
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "中"] },
              series: [{ name: "S1", values: [1, 2] }],
            },
          ],
        }),
      ),
    );

    const resolution = await resolveText(doc);
    const emitted = await emit(resolution, { embedFonts: "subset" });
    const parts = unzipSync(emitted.pptx);
    const presXml = strFromU8(parts["ppt/presentation.xml"]!);
    const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);

    assert.match(presXml, /<p:font typeface="Jost\*"/u);
    assert.match(presXml, /<p:font typeface="Synthetic CJK"/u);
    assert.match(
      slideXml,
      /<a:latin typeface="Jost\*"[^/]*\/><a:ea typeface="Synthetic CJK"[^/]*\/><a:cs typeface="Jost\*"\/>/u,
    );
  });

  it("emits differential <a:rPr> slots for bound placeholders and falls back to fontFamily when EA is unconfigured", async () => {
    const latinFont = font("Jost*", [{ weight: 400, data: jostBookBytes }]);
    const notoEa = font(
      "Noto Sans CJK SC",
      [{ weight: 400, data: notoScWoff2Bytes }],
      { substitute: true },
    );

    const layoutDef = defineSlideLayout({
      name: "DualPh",
      placeholders: {
        title: {
          type: "title",
          style: {
            left: 20,
            top: 20,
            width: 400,
            height: 60,
            fontFamily: "major",
            eastAsianFontFamily: "major",
          },
        },
      },
    });

    const doc = deck({
      width: 640,
      height: 360,
      theme: defineTheme({
        fonts: {
          major: latinFont,
          minor: latinFont,
          majorEastAsian: notoEa,
          minorEastAsian: notoEa,
        },
      }),
    }).append(
      slideMaster({ id: "m1" }).append(slideLayout(layoutDef)),
      slide({
        id: "ph-slide",
        layout: layoutDef,
        placeholders: {
          title: [
            paragraph([
              span("OnlyEA", { style: { eastAsianFontFamily: notoEa } }),
              span("OnlyLatin", { style: { fontFamily: latinFont } }),
            ]),
          ],
        },
      }),
    );

    const slideXml = strFromU8(
      unzipSync((await emit(await resolveText(doc))).pptx)[
        "ppt/slides/slide1.xml"
      ]!,
    );
    assert.match(
      slideXml,
      /<a:rPr><a:ea typeface="Noto Sans CJK SC"[^/]*\/><\/a:rPr><a:t xml:space="preserve">OnlyEA<\/a:t>/u,
    );
    assert.match(
      slideXml,
      /<a:rPr><a:latin typeface="Jost\*"[^/]*\/><a:cs typeface="Jost\*"\/><\/a:rPr><a:t xml:space="preserve">OnlyLatin<\/a:t>/u,
    );

    // Legacy single-script fallback: when neither eastAsianFontFamily nor theme minorEastAsian is set,
    // CJK characters route to the author's fontFamily (e.g. reporting missing glyph on latin-only Jost).
    const legacyFailDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "legacy" }).append(
        text("中文", {
          id: "t1",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 100,
            height: "auto",
            fontFamily: latinFont,
          },
        }),
      ),
    );
    await assert.rejects(
      async () =>
        emit(await resolveText(legacyFailDoc), { embedFonts: "full" }),
      (err: unknown) =>
        err instanceof BuildError &&
        err.diagnostics.some((d) => d.code === "font-missing-glyph"),
    );
  });

  it("roundtrips dual-script themes, fromFontCollection fonts, and differential slots across import and codegen", async () => {
    const cjkTtfBytes = createSyntheticCjkTtf(
      "Synthetic CJK",
      [0x4e2d, 0x6587],
    );
    const mixedTtcBytes = buildTestTtc([jostBookBytes, cjkTtfBytes]);
    const latinFont = fromFontCollection(mixedTtcBytes, "Jost*");
    const cjkFont = fromFontCollection(mixedTtcBytes, "Synthetic CJK");

    const dualTheme = defineTheme({
      name: "Dual Roundtrip",
      fonts: {
        major: latinFont,
        minor: latinFont,
        majorEastAsian: cjkFont,
        minorEastAsian: cjkFont,
      },
    });

    const doc = deck({ width: 640, height: 360, theme: dualTheme }).append(
      slide({
        id: "s1",
        footer: {
          text: "Footer 中文",
          style: { fontFamily: latinFont, eastAsianFontFamily: cjkFont },
        },
      }).append(
        text(
          [
            paragraph([
              span("OnlyEA 中文", { style: { eastAsianFontFamily: cjkFont } }),
              span("Both", {
                style: { fontFamily: latinFont, eastAsianFontFamily: cjkFont },
              }),
            ]),
          ],
          {
            id: "tx",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 300,
              height: 60,
              fontSize: 16,
            },
          },
        ),
        shape("Shape 中文", {
          id: "shp",
          style: {
            position: "absolute",
            left: 20,
            top: 90,
            width: 200,
            height: 50,
            fontFamily: latinFont,
            eastAsianFontFamily: cjkFont,
          },
        }),
        table({
          id: "tbl",
          columns: [160],
          style: { position: "absolute", left: 20, top: 150, width: 160 },
        }).append(
          row().append(
            cell("Cell 中文", {
              style: { fontFamily: latinFont, eastAsianFontFamily: cjkFont },
            }),
          ),
        ),
        chart({
          id: "cht",
          title: {
            text: "Chart 中文",
            style: { fontFamily: latinFont, eastAsianFontFamily: cjkFont },
          },
          style: {
            position: "absolute",
            left: 240,
            top: 90,
            width: 360,
            height: 200,
            fontFamily: latinFont,
            eastAsianFontFamily: cjkFont,
          },
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "中"] },
              series: [{ name: "S1", values: [1, 2] }],
            },
          ],
        }),
      ),
    );

    const emitted = await emit(await resolveText(doc), { embedFonts: "full" });
    assert.deepEqual((await validatePptx(emitted.pptx)).errors, []);

    const importer = createImporter(documentCapabilities);
    const imported = await importer(emitted.pptx);
    const importedTheme = imported.document.props["theme"] as Theme;
    assert.equal(isFont(importedTheme.fonts.major), true);
    assert.equal(isFont(importedTheme.fonts.minor), true);
    assert.equal(isFont(importedTheme.fonts.majorEastAsian), true);
    assert.equal(isFont(importedTheme.fonts.minorEastAsian), true);
    assert.equal(
      (importedTheme.fonts.minorEastAsian as { family: string }).family,
      "Synthetic CJK",
    );

    const generate = createCodegen(documentCapabilities);
    for (const target of ["vanilla", "react"] as const) {
      const code = generate(imported.document, { target });
      const entrySource = code.files[code.entry] as string;
      assert.match(entrySource, /majorEastAsian/u);
      assert.match(entrySource, /minorEastAsian/u);
      assert.match(entrySource, /eastAsianFontFamily/u);
    }

    // Imported AST still builds and validates cleanly with preserved orthogonal slots.
    const rebuilt = await emit(await resolveText(imported.document), {
      embedFonts: "full",
    });
    assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
  });

  it("routes East Asian ambiguous punctuation by lang and paragraph context, keeps exclusions in Latin, and routes boundary spaces adjacent to Latin to the Latin slot", async () => {
    const latinFont = font("Jost*", [{ weight: 400, data: jostBookBytes }]);
    const notoEa = font(
      "Noto Sans CJK SC",
      [{ weight: 400, data: notoScWoff2Bytes }],
      { substitute: true },
    );
    const partialEaTtf = createSyntheticCjkTtf("Partial CJK", [0x4e2d, 0x6587]);
    const partialEaFont = font("Partial CJK", [
      { weight: 400, data: partialEaTtf },
    ]);

    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "s1" }).append(
        text("“A”", {
          id: "zh-quotes",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "zh-CN",
          },
        }),
        text("“A”", {
          id: "en-quotes",
          style: {
            position: "absolute",
            left: 20,
            top: 60,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "en-US",
          },
        }),
        text([paragraph(["中文", span("“A”")])], {
          id: "undeclared-adjacent-ea",
          style: {
            position: "absolute",
            left: 20,
            top: 100,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
          },
        }),
        text("“A”", {
          id: "undeclared-pure-latin",
          style: {
            position: "absolute",
            left: 20,
            top: 140,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
          },
        }),
        text("±×÷→①■", {
          id: "zh-ambiguous-symbols",
          style: {
            position: "absolute",
            left: 20,
            top: 180,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "ja-JP",
          },
        }),
        text("60° · 18%–22% μД", {
          id: "zh-exclusions",
          style: {
            position: "absolute",
            left: 20,
            top: 220,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "ko-KR",
          },
        }),
        text("“中文”", {
          id: "ea-missing-quote-fallback",
          style: {
            position: "absolute",
            left: 20,
            top: 260,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: partialEaFont,
            lang: "zh-CN",
          },
        }),
        text("约占可溶物 45%", {
          id: "cjk-space-latin",
          style: {
            position: "absolute",
            left: 20,
            top: 300,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "zh-CN",
          },
        }),
      ),
    );

    const resolution = await resolveText(doc);
    const s1 = resolution.slide("s1");

    const zhQuotes = s1.get("zh-quotes").textMetrics!;
    const enQuotes = s1.get("en-quotes").textMetrics!;
    assert.equal(zhQuotes.status, "measured");
    assert.equal(enQuotes.status, "measured");
    // NotoSansSC quotes are 1000 units wide vs Jost 475 units at 24px (18pt) -> +25.2px difference.
    assert.ok(zhQuotes.content.width > enQuotes.content.width + 20);

    // Undeclared lang adjacent to CJK across runs in the same paragraph routes quotes to EA.
    const undeclaredAdj = s1.get("undeclared-adjacent-ea").textMetrics!;
    const undeclaredPureLatin = s1.get("undeclared-pure-latin").textMetrics!;
    assert.equal(undeclaredAdj.status, "measured");
    assert.equal(undeclaredPureLatin.status, "measured");
    assert.equal(undeclaredPureLatin.content.width, enQuotes.content.width);
    assert.ok(
      undeclaredAdj.content.width > undeclaredPureLatin.content.width + 45,
    );

    // ja-JP routes arrows/circled/geometric/operators to EA without missing glyphs on Jost.
    assert.equal(
      s1.get("zh-ambiguous-symbols").textMetrics?.status,
      "measured",
    );

    // Exclusions (° · – μ Д) remain in Latin slot even with ko-KR; NotoSansSC lacks nothing here
    // but its widths for °/–/·/μ/Д differ from Jost, so compare against en-US Jost width.
    const koExclusions = s1.get("zh-exclusions").textMetrics!;
    assert.equal(koExclusions.status, "measured");

    // Partial EA font lacking “/” falls back to Latin instead of failing measurement.
    assert.equal(
      s1.get("ea-missing-quote-fallback").textMetrics?.status,
      "measured",
    );

    // Boundary space before Latin/digits ("约占可溶物 45%") uses Jost space (300u) > NotoSansSC space (224u).
    const cjkWithSpace = s1.get("cjk-space-latin").textMetrics!;
    assert.equal(cjkWithSpace.status, "measured");
    const cjkWithoutSpaceDoc = deck({ width: 640, height: 360 }).append(
      slide({ id: "s1" }).append(
        text("约占可溶物45%", {
          id: "no-space",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "zh-CN",
          },
        }),
        text("60° · 18%–22% μД", {
          id: "en-exclusions",
          style: {
            position: "absolute",
            left: 20,
            top: 60,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "en-US",
          },
        }),
      ),
    );
    const noSpaceRes = (await resolveText(cjkWithoutSpaceDoc)).slide("s1");
    const noSpaceWidth = noSpaceRes.get("no-space").textMetrics!;
    const enExclusions = noSpaceRes.get("en-exclusions").textMetrics!;
    assert.equal(noSpaceWidth.status, "measured");
    assert.equal(enExclusions.status, "measured");
    assert.equal(koExclusions.content.width, enExclusions.content.width);
    // Difference must reflect Jost space (300u at 18pt = 7.2px), not NotoSansSC space (224u = 5.376px).
    assert.ok(
      cjkWithSpace.content.width - noSpaceWidth.content.width >= 7.0,
      `Expected Latin space delta >= 7.0px, got ${cjkWithSpace.content.width - noSpaceWidth.content.width}`,
    );

    // Undeclared lang must never be injected into emitted XML; subset embedding collects partial EA only for 中文.
    const emitted = await emit(resolution);
    const slideXml = strFromU8(
      unzipSync(emitted.pptx)["ppt/slides/slide1.xml"]!,
    );
    const undeclaredSp = slideXml
      .split("<p:sp>")
      .find((sp) => sp.includes("undeclared-pure-latin") || sp.includes("“A”"));
    assert.ok(undeclaredSp !== undefined);
    const pureLatinSp = slideXml
      .split("<p:sp>")
      .find(
        (sp) =>
          !sp.includes("zh-CN") &&
          !sp.includes("en-US") &&
          sp.includes(">“A”<"),
      );
    assert.ok(pureLatinSp !== undefined);
    assert.equal(pureLatinSp.includes('lang="'), false);

    // Verify subset embedding succeeds when partialEaFont only covers 中文 and “” falls back to Jost.
    const subsetDoc = deck({ width: 640, height: 360 }).append(
      slide({ id: "sub" }).append(
        text("“中文”", {
          id: "sub-txt",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: "auto",
            height: "auto",
            fontSize: 24,
            fontFamily: latinFont,
            eastAsianFontFamily: partialEaFont,
            lang: "zh-CN",
          },
        }),
      ),
    );
    const subsetEmitted = await emit(await resolveText(subsetDoc), {
      embedFonts: "subset",
    });
    assert.ok(subsetEmitted.pptx.byteLength > 0);
  });

  it("applies unkerned hmtx upper bound, per-piece rounding envelopes, and trailing-grapheme positive letterSpacing", async () => {
    const latinFont = font("Jost*", [{ weight: 400, data: jostBookBytes }]);
    const notoEa = font(
      "Noto Sans CJK SC",
      [{ weight: 400, data: notoScWoff2Bytes }],
      { substitute: true },
    );

    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "env" }).append(
        // "AV" in Jost at 24px (18pt): shaped = 1220u (29.28px), unkerned = 1320u (31.68px -> 31.833px).
        text("AV", {
          id: "kern-pair",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            fontSize: 24,
            padding: 0,
          },
        }),
        // Single char "A" (660u at 18pt = 15.84px -> ceil 1/8pt = 11.875pt + 1/8pt round... let's compare pos/neg spc).
        text("AB", {
          id: "spc-none",
          style: {
            position: "absolute",
            left: 20,
            top: 60,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            fontSize: 24,
            padding: 0,
          },
        }),
        text("AB", {
          id: "spc-pos",
          style: {
            position: "absolute",
            left: 20,
            top: 100,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            fontSize: 24,
            letterSpacing: 4,
            padding: 0,
          },
        }),
        text("AB", {
          id: "spc-neg",
          style: {
            position: "absolute",
            left: 20,
            top: 140,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            fontSize: 24,
            letterSpacing: -4,
            padding: 0,
          },
        }),
        // Multi-piece line: each piece is rounded independently and summed.
        text("目标 18%–22%", {
          id: "multi-piece",
          style: {
            position: "absolute",
            left: 20,
            top: 180,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "zh-CN",
            fontSize: 16,
            padding: 0,
          },
        }),
        text("目标", {
          id: "piece-ea",
          style: {
            position: "absolute",
            left: 20,
            top: 220,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "zh-CN",
            fontSize: 16,
            padding: 0,
          },
        }),
        text(" 18%–22%", {
          id: "piece-latin",
          style: {
            position: "absolute",
            left: 20,
            top: 260,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            eastAsianFontFamily: notoEa,
            lang: "zh-CN",
            fontSize: 16,
            padding: 0,
          },
        }),
      ),
    );

    const s = (await resolveText(doc)).slide("env");
    const avMetrics = s.get("kern-pair").textMetrics!;
    assert.equal(avMetrics.status, "measured");
    // Unkerned "AV" at 18pt = 1320/1000 * 18 * 4/3 = 31.68px (exceeds shaped 29.28px).
    assert.ok(avMetrics.content.width >= 31.68);

    const spcNone = s.get("spc-none").textMetrics!;
    const spcPos = s.get("spc-pos").textMetrics!;
    const spcNeg = s.get("spc-neg").textMetrics!;
    assert.equal(spcNone.status, "measured");
    assert.equal(spcPos.status, "measured");
    assert.equal(spcNeg.status, "measured");
    // Positive letterSpacing=4 on 2 graphemes adds 2 * 4 = 8px (includes trailing visible grapheme).
    assert.ok(
      Math.abs(spcPos.content.width - spcNone.content.width - 8) < 1e-6,
    );
    // Negative letterSpacing=-4 on 2 graphemes subtracts only 1 * 4 = 4px (keeps trailing grapheme conservative).
    assert.ok(
      Math.abs(spcNone.content.width - spcNeg.content.width - 4) < 1e-6,
    );

    const multi = s.get("multi-piece").textMetrics!;
    const pEa = s.get("piece-ea").textMetrics!;
    const pLat = s.get("piece-latin").textMetrics!;
    assert.equal(multi.status, "measured");
    assert.equal(pEa.status, "measured");
    assert.equal(pLat.status, "measured");
    assert.ok(
      Math.abs(multi.content.width - (pEa.content.width + pLat.content.width)) <
        1e-6,
    );
  });

  it("includes 1-twip per-glyph bold overhang in the twip width envelope without inflating non-bold runs", async () => {
    const sample = "萃取动力学";
    const cps = Array.from(sample, (ch) => ch.codePointAt(0)!);
    const latinFont = font("Jost*", [
      { weight: 400, data: jostBookBytes },
      { weight: 700, data: jostBoldBytes },
    ]);
    const eaRegularBytes = createSyntheticCjkTtf("Synthetic CJK", cps, {
      advanceWidth: 1000,
    });
    const eaBoldBytes = createSyntheticCjkTtf("Synthetic CJK", cps, {
      weightClass: 700,
      bold: true,
      advanceWidth: 1000,
    });
    const eaFont = font("Synthetic CJK", [
      { weight: 400, data: eaRegularBytes },
      { weight: 700, data: eaBoldBytes },
    ]);

    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "wps-bold" }).append(
        text(sample, {
          id: "cjk-bold",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            eastAsianFontFamily: eaFont,
            fontSize: 11.5,
            fontWeight: 700,
            padding: 0,
          },
        }),
        text(sample, {
          id: "cjk-regular",
          style: {
            position: "absolute",
            left: 20,
            top: 60,
            width: "auto",
            height: "auto",
            fontFamily: latinFont,
            eastAsianFontFamily: eaFont,
            fontSize: 11.5,
            fontWeight: 400,
            padding: 0,
          },
        }),
      ),
    );

    const s = (await resolveText(doc)).slide("wps-bold");
    const boldMetrics = s.get("cjk-bold").textMetrics!;
    const regularMetrics = s.get("cjk-regular").textMetrics!;
    assert.equal(boldMetrics.status, "measured");
    assert.equal(regularMetrics.status, "measured");

    // 11.5px -> 8.63pt -> tenths = 8.7pt; 5 * (8.70 + 0.05)pt = 43.75pt = 58.333...px.
    const expectedBoldPx = (43.75 * 4) / 3;
    assert.ok(
      boldMetrics.content.width >= expectedBoldPx - 1e-9,
      `Expected bold width >= ${expectedBoldPx}px (43.75pt), got ${boldMetrics.content.width}px`,
    );
    // Non-bold stays on the exact 0.1pt twip grid: 5 * 8.70pt = 43.50pt = 58.0px.
    assert.ok(
      Math.abs(regularMetrics.content.width - 58) < 1e-6,
      `Expected regular width = 58px (43.50pt), got ${regularMetrics.content.width}px`,
    );
  });

  it("aligns minContentWidth and fractional horizontal padding insets so auto-width Text in Grid auto columns and padded Text never truncate inner EMU width", async () => {
    const jostFont = font("Jost*", [{ weight: 400, data: jostBookBytes }]);

    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "emu-guards" }).append(
        box({
          id: "grid-host",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            display: "grid",
            gridTemplateColumns: "auto 1fr",
            width: 400,
          },
        }).append(
          text("03", {
            id: "grid-auto-text",
            style: {
              fontFamily: jostFont,
              fontSize: "8.3pt",
              padding: 0,
            },
          }),
          box({ id: "grid-spacer", style: { height: 20 } }),
        ),
        text("03", {
          id: "padded-frac-text",
          style: {
            position: "absolute",
            left: 20,
            top: 100,
            width: "auto",
            height: "auto",
            fontFamily: jostFont,
            fontSize: "12pt",
            paddingLeft: 6.5,
            paddingRight: 6.5,
          },
        }),
      ),
    );

    const resolution = await resolveText(doc);
    const s = resolution.slide("emu-guards");
    const gridText = s.get("grid-host").get("grid-auto-text");
    const paddedText = s.get("padded-frac-text");
    assert.equal(gridText.textMetrics?.status, "measured");
    assert.equal(gridText.textMetrics.fits, true);
    assert.equal(paddedText.textMetrics?.status, "measured");
    assert.equal(paddedText.textMetrics.fits, true);

    const emitted = await emit(resolution);
    const validation = await validatePptx(emitted.pptx);
    assert.deepEqual(validation.errors, []);

    const slideXml = strFromU8(
      unzipSync(emitted.pptx)["ppt/slides/slide1.xml"]!,
    );
    const spBlocks = [...slideXml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/gu)].map(
      (m) => m[0],
    );
    assert.equal(spBlocks.length, 2);

    const extractExtCxAndInsets = (spXml: string) => {
      const cxMatch = /<a:ext cx="(\d+)"/u.exec(spXml);
      const lInsMatch = /lIns="(\d+)"/u.exec(spXml);
      const rInsMatch = /rIns="(\d+)"/u.exec(spXml);
      assert.ok(cxMatch && lInsMatch && rInsMatch);
      return {
        cx: Number(cxMatch[1]),
        lIns: Number(lInsMatch[1]),
        rIns: Number(rInsMatch[1]),
      };
    };

    const gridSp = extractExtCxAndInsets(spBlocks[0]!);
    const requiredGridInnerEmu = Math.ceil(
      gridText.textMetrics.content.width * 9525 - 1e-9,
    );
    assert.ok(
      gridSp.cx - gridSp.lIns - gridSp.rIns >= requiredGridInnerEmu,
      `Expected grid auto-col inner EMU ${gridSp.cx - gridSp.lIns - gridSp.rIns} >= ${requiredGridInnerEmu}`,
    );

    const paddedSp = extractExtCxAndInsets(spBlocks[1]!);
    const requiredPaddedInnerEmu = Math.ceil(
      paddedText.textMetrics.content.width * 9525 - 1e-9,
    );
    assert.ok(
      paddedSp.cx - paddedSp.lIns - paddedSp.rIns >= requiredPaddedInnerEmu,
      `Expected padded inner EMU ${paddedSp.cx - paddedSp.lIns - paddedSp.rIns} >= ${requiredPaddedInnerEmu}`,
    );
  });

  it("enforces float32/EMU inner width invariants above 1024px in Grid/Flex, with large float32-truncated padding, and on auto-width Shape", async () => {
    const jostFont = font("Jost*", [{ weight: 400, data: jostBookBytes }]);
    const longToken =
      "SPECIALTY_COFFEE_MONOGRAPH_EXTRACTION_GUIDE_BARISTA_CHECKLIST";

    const doc = deck({ width: 1400, height: 600 }).append(
      slide({ id: "emu-round2" }).append(
        box({
          id: "grid-1024",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            display: "grid",
            gridTemplateColumns: "auto 1fr",
            width: 1200,
          },
        }).append(
          text(longToken, {
            id: "grid-long-text",
            style: {
              fontFamily: jostFont,
              fontSize: "24.5pt",
              padding: 0,
            },
          }),
          box({ id: "grid-spacer", style: { height: 20 } }),
        ),
        box({
          id: "flex-1024",
          style: {
            position: "absolute",
            left: 20,
            top: 100,
            display: "flex",
            width: 100,
          },
        }).append(
          text(longToken, {
            id: "flex-long-text",
            style: {
              fontFamily: jostFont,
              fontSize: "24.5pt",
              padding: 0,
            },
          }),
        ),
        text("03", {
          id: "padded-139",
          style: {
            position: "absolute",
            left: 20,
            top: 200,
            width: "auto",
            height: "auto",
            fontFamily: jostFont,
            fontSize: "16pt",
            paddingLeft: 139.3,
            paddingRight: 139.3,
          },
        }),
        shape("03", {
          id: "auto-shape",
          style: {
            position: "absolute",
            left: 20,
            top: 280,
            width: "auto",
            height: "auto",
            fontFamily: jostFont,
            fontSize: "12pt",
            paddingLeft: 6.5,
            paddingRight: 6.5,
          },
        }),
      ),
    );

    const resolution = await resolveText(doc);
    const s = resolution.slide("emu-round2");
    const gridLong = s.get("grid-1024").get("grid-long-text");
    const flexLong = s.get("flex-1024").get("flex-long-text");
    const padded139 = s.get("padded-139");
    const autoShape = s.get("auto-shape");

    assert.equal(gridLong.textMetrics?.status, "measured");
    assert.equal(gridLong.textMetrics.fits, true);
    assert.equal(flexLong.textMetrics?.status, "measured");
    assert.equal(flexLong.textMetrics.fits, true);
    assert.equal(padded139.textMetrics?.status, "measured");
    assert.equal(padded139.textMetrics.fits, true);
    assert.equal(autoShape.textMetrics?.status, "measured");
    assert.equal(autoShape.textMetrics.fits, true);

    const emitted = await emit(resolution);
    const validation = await validatePptx(emitted.pptx);
    assert.deepEqual(validation.errors, []);

    const slideXml = strFromU8(
      unzipSync(emitted.pptx)["ppt/slides/slide1.xml"]!,
    );
    const spBlocks = [...slideXml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/gu)].map(
      (m) => m[0],
    );
    assert.equal(spBlocks.length, 4);

    const extractExtCxAndInsets = (spXml: string) => {
      const cxMatch = /<a:ext cx="(\d+)"/u.exec(spXml);
      const lInsMatch = /lIns="(\d+)"/u.exec(spXml);
      const rInsMatch = /rIns="(\d+)"/u.exec(spXml);
      assert.ok(cxMatch && lInsMatch && rInsMatch);
      return {
        cx: Number(cxMatch[1]),
        lIns: Number(lInsMatch[1]),
        rIns: Number(rInsMatch[1]),
      };
    };

    const checks = [
      {
        label: "grid-long-text",
        sp: spBlocks[0]!,
        contentWidth: gridLong.textMetrics.content.width,
      },
      {
        label: "flex-long-text",
        sp: spBlocks[1]!,
        contentWidth: flexLong.textMetrics.content.width,
      },
      {
        label: "padded-139",
        sp: spBlocks[2]!,
        contentWidth: padded139.textMetrics.content.width,
      },
      {
        label: "auto-shape",
        sp: spBlocks[3]!,
        contentWidth: autoShape.textMetrics.content.width,
      },
    ] as const;

    for (const { label, sp, contentWidth } of checks) {
      const { cx, lIns, rIns } = extractExtCxAndInsets(sp);
      const requiredInnerEmu = Math.ceil(contentWidth * 9525 - 1e-9);
      assert.ok(
        cx - lIns - rIns >= requiredInnerEmu,
        `${label}: expected inner EMU ${cx - lIns - rIns} >= ${requiredInnerEmu} (cx=${cx}, lIns=${lIns}, rIns=${rIns})`,
      );
    }
  });
});
