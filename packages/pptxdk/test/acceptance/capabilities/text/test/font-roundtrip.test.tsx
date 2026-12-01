import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import { font } from "@pptxdk/core/document";
import { deck, shape, slide } from "@pptxdk/core/document";
import { defineTheme } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { createCodegen, createImporter } from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strToU8, unzipSync, zipSync } from "fflate";
import { PNG } from "pngjs";
import { createElement } from "react";
import { describe, it } from "vitest";

import { P, Span, Text } from "../../../adapters.ts";
import { paint } from "../../../adapters.ts";
import { Deck, Slide, expandDocument } from "../../../adapters.ts";

// Exercise the resolver without the standard distribution’s bundled fonts.
const resolveDocument = createResolver(documentCapabilities, []);
const importDocument = createImporter(documentCapabilities);

const jostRegular = new Uint8Array(
  readFileSync(
    new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
  ),
);
const jostBold = new Uint8Array(
  readFileSync(
    new URL("../../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
  ),
);
const jostFont = font("Jost*", [
  { weight: 400, data: jostRegular },
  { weight: 700, data: jostBold },
]);

function withSyntheticTable(source: Uint8Array, tag: string): Uint8Array {
  const buf = Buffer.from(source);
  const numTables = buf.readUInt16BE(4);
  const headerSize = 12 + numTables * 16;
  const nextNumTables = numTables + 1;
  const nextHeaderSize = 12 + nextNumTables * 16;
  const records: {
    tag: string;
    checkSum: number;
    offset: number;
    length: number;
  }[] = [];
  for (let i = 0; i < numTables; i += 1) {
    const off = 12 + i * 16;
    records.push({
      tag: buf.subarray(off, off + 4).toString("ascii"),
      checkSum: buf.readUInt32BE(off + 4),
      offset: buf.readUInt32BE(off + 8) + 16,
      length: buf.readUInt32BE(off + 12),
    });
  }
  records.push({
    tag,
    checkSum: 0,
    offset: buf.length + 16,
    length: 16,
  });
  records.sort((a, b) => (a.tag < b.tag ? -1 : a.tag > b.tag ? 1 : 0));
  const out = Buffer.alloc(buf.length + 32);
  buf.copy(out, 0, 0, 12);
  out.writeUInt16BE(nextNumTables, 4);
  const entrySelector = Math.floor(Math.log2(nextNumTables));
  const searchRange = (1 << entrySelector) * 16;
  out.writeUInt16BE(searchRange, 6);
  out.writeUInt16BE(entrySelector, 8);
  out.writeUInt16BE(nextNumTables * 16 - searchRange, 10);
  for (let i = 0; i < records.length; i += 1) {
    const off = 12 + i * 16;
    out.write(records[i]!.tag, off, 4, "ascii");
    out.writeUInt32BE(records[i]!.checkSum, off + 4);
    out.writeUInt32BE(records[i]!.offset, off + 8);
    out.writeUInt32BE(records[i]!.length, off + 12);
  }
  buf.copy(out, nextHeaderSize, headerSize);
  return new Uint8Array(out);
}

describe("Embedded font resource roundtrip & isolation", () => {
  it("imports full and subset embedded EOT fonts with detached bytes so paint() renders PNG after inputBytes.fill(0)", async () => {
    for (const embedFonts of ["full", "subset"] as const) {
      const doc = await expandDocument(
        createElement(
          Deck,
          {
            width: 640,
            height: 360,
            theme: defineTheme({ fonts: { minor: jostFont, major: jostFont } }),
          },
          createElement(
            Slide,
            { id: "fonts" },
            createElement(
              Text,
              {
                id: "headline",
                style: {
                  position: "absolute",
                  left: 32,
                  top: 28,
                  width: 360,
                  height: 80,
                  fontFamily: "minor",
                  fontSize: "24pt",
                  color: "#0F172A",
                },
              },
              createElement(
                P,
                null,
                "Theme ",
                createElement(
                  Span,
                  { style: { fontFamily: jostFont, fontWeight: "bold" } },
                  "Bold",
                ),
              ),
            ),
          ),
        ),
      );

      const initialEmit = await emit(await resolveDocument(doc), {
        embedFonts,
      });
      const pptxCopy = new Uint8Array(initialEmit.pptx);
      const pendingImported = importDocument(pptxCopy);
      // Zero caller buffer immediately to prove embedded font bytes are detached.
      pptxCopy.fill(0);
      const imported = await pendingImported;

      assert.deepEqual(imported.report.diagnostics, []);

      const importedResolution = await resolveDocument(imported.document);
      const painted = await paint(importedResolution);
      assert.equal(painted.pages.length, 1);
      assert.deepEqual(painted.pages[0]?.errors, []);
      assert.ok(painted.pages[0]?.png instanceof Uint8Array);
      const decoded = PNG.sync.read(Buffer.from(painted.pages[0].png));
      assert.equal(decoded.width, 640);
      assert.equal(decoded.height, 360);

      const reemitted = await emit(importedResolution, { embedFonts });
      const validation = await validatePptx(reemitted.pptx);
      assert.deepEqual(validation.errors, []);
      assert.equal(validation.slides[0]?.objects[0]?.text?.text, "Theme Bold");
      assert.ok(
        Object.keys(unzipSync(reemitted.pptx)).some(
          (entry) =>
            entry.startsWith("ppt/fonts/") && entry.endsWith(".fntdata"),
        ),
      );
    }
  });

  it("attaches imported embedded fonts to Shape.style so paint() renders shape text after inputBytes.fill(0)", async () => {
    const doc = deck({ width: 480, height: 270 }).append(
      slide({ id: "shape-font" }).append(
        shape("Shape Embedded Font", {
          id: "badge",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 240,
            height: 80,
            background: "#2563EB",
            fontFamily: jostFont,
            fontSize: 16,
            color: "#FFFFFF",
          },
        }),
      ),
    );
    const initialEmit = await emit(await resolveDocument(doc), {
      embedFonts: "full",
    });
    const copy = new Uint8Array(initialEmit.pptx);
    const pendingImported = importDocument(copy);
    copy.fill(0);
    const imported = await pendingImported;
    assert.deepEqual(imported.report.diagnostics, []);

    const painted = await paint(await resolveDocument(imported.document));
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.ok(painted.pages[0]?.png instanceof Uint8Array);
  });

  it("isolates compressed, obfuscated, and corrupt .fntdata gracefully while preserving editable text", async () => {
    const doc = await expandDocument(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Text,
            {
              id: "t1",
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 240,
                height: 60,
                fontFamily: jostFont,
                fontSize: "18pt",
              },
            },
            "Keep Editable",
          ),
        ),
      ),
    );
    const base = await emit(await resolveDocument(doc), { embedFonts: "full" });
    const baseEntries = unzipSync(base.pptx);
    const fontPart = Object.keys(baseEntries).find(
      (entry) => entry.startsWith("ppt/fonts/") && entry.endsWith(".fntdata"),
    )!;
    assert.ok(fontPart !== undefined);

    // 1. Compressed EOT (flags |= 0x00000004)
    const compressedBytes = new Uint8Array(baseEntries[fontPart]!);
    new DataView(compressedBytes.buffer).setUint32(12, 0x00000004, true);
    const compressedZip = zipSync({
      ...baseEntries,
      [fontPart]: compressedBytes,
    });
    const compressedImported = await importDocument(compressedZip);
    assert.ok(
      compressedImported.report.diagnostics.some(
        (d) =>
          d.code === "unsupported-mechanism" &&
          d.mechanismHint === "compressed-eot",
      ),
    );

    // 2. XOR-obfuscated EOT (flags |= 0x10000000)
    const obfuscatedBytes = new Uint8Array(baseEntries[fontPart]!);
    new DataView(obfuscatedBytes.buffer).setUint32(12, 0x10000000, true);
    const obfuscatedZip = zipSync({
      ...baseEntries,
      [fontPart]: obfuscatedBytes,
    });
    const obfuscatedImported = await importDocument(obfuscatedZip);
    assert.ok(
      obfuscatedImported.report.diagnostics.some(
        (d) =>
          d.code === "unsupported-mechanism" &&
          d.mechanismHint === "obfuscated-eot",
      ),
    );

    // 3. Corrupt font bytes
    const corruptZip = zipSync({
      ...baseEntries,
      [fontPart]: strToU8("not-a-font"),
    });
    const corruptImported = await importDocument(corruptZip);
    assert.ok(
      corruptImported.report.diagnostics.some((d) => d.code === "corrupt-part"),
    );

    // Text remains editable and re-emittable in all cases.
    const rebuilt = await emit(await resolveDocument(corruptImported.document));
    const validation = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validation.errors, []);
    assert.equal(validation.slides[0]?.objects[0]?.text?.text, "Keep Editable");
  });

  it("imports unembedded text cleanly and preserves native semantics even when paint() reports missing outline font", async () => {
    const doc = await expandDocument(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Text,
            {
              id: "t1",
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 240,
                height: 60,
                fontFamily: "MissingPreviewFamily",
                fontSize: "20pt",
              },
            },
            "Still Native",
          ),
        ),
      ),
    );

    const initial = await emit(await resolveDocument(doc));
    const imported = await importDocument(new Uint8Array(initial.pptx));
    assert.deepEqual(imported.report.diagnostics, []);

    const generated = createCodegen(documentCapabilities)(imported.document, {
      target: "vanilla",
    });
    assert.deepEqual(Object.keys(generated.files), [generated.entry]);
    assert.match(
      String(generated.files[generated.entry]),
      /MissingPreviewFamily/,
    );
    const resolution = await resolveDocument(imported.document);
    const painted = await paint(resolution);
    assert.equal(painted.pages[0]?.svg, undefined);
    assert.equal(painted.pages[0]?.png, undefined);
    assert.equal(painted.pages[0]?.errors[0]?.code, "preview-missing-font");

    const reemitted = await emit(resolution);
    const validation = await validatePptx(reemitted.pptx);
    assert.deepEqual(validation.errors, []);
    assert.equal(
      validation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontFamily,
      "MissingPreviewFamily",
    );
    assert.equal(
      validation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      20,
    );

    // Color font (COLR table) imports cleanly and preserves native semantics while paint() rejects color font preview.
    const colrFont = font(
      "ColrJost",
      [{ weight: 400, data: withSyntheticTable(jostRegular, "COLR") }],
      { substitute: true },
    );
    const colrDoc = await expandDocument(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "colr" },
          createElement(
            Text,
            {
              id: "c1",
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 240,
                height: 60,
                fontFamily: colrFont,
                fontSize: "16pt",
              },
            },
            "Color Font Text",
          ),
        ),
      ),
    );
    const colrInitial = await emit(await resolveDocument(colrDoc));
    const colrImported = await importDocument(new Uint8Array(colrInitial.pptx));
    assert.deepEqual(colrImported.report.diagnostics, []);
    const colrRes = await resolveDocument(colrImported.document);
    const colrPaint = await paint(colrRes);
    assert.equal(colrPaint.pages[0]?.svg, undefined);
    assert.equal(colrPaint.pages[0]?.png, undefined);
    // Unembedded color font roundtrip lacks embedded outline bytes, so preview reports preview-missing-font.
    assert.equal(colrPaint.pages[0]?.errors[0]?.code, "preview-missing-font");
    const colrValidation = await validatePptx((await emit(colrRes)).pptx);
    assert.deepEqual(colrValidation.errors, []);
    assert.equal(
      colrValidation.slides[0]?.objects[0]?.text?.text,
      "Color Font Text",
    );
  });
});
