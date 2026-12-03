import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { build, codegen, font, importPptx } from "@officedk/pptxdk";
import { previewPng } from "@officedk/pptxdk/node";
import { preview } from "@officedk/pptxdk/preview";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { decodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import { rebuildGeneratedSourceRelocated } from "./helpers/codegen-acceptance.ts";

it("renders and rebuilds full and subset PowerPoint MTX fonts and uncompressed subsets offline", async () => {
  const data = readFileSync(
    new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
  );
  const original = await build(
    deck({ width: 240, height: 100 }).append(
      slide({ id: "embedded" }).append(
        text("ABC", {
          style: {
            width: 200,
            height: 80,
            fontSize: 30,
            fontFamily: font("Jost*", [{ data }]),
          },
        }),
      ),
    ),
    { embedFonts: "full" },
  );
  // The compressed parts are unchanged PowerPoint output. Silkscreen is from
  // shbernal/pptx-ts test/read/fixtures/embedded-fonts.pptx (font1.fntdata).
  // Poppins is font9.fntdata from the One Skill Slide Zoom (2025) PowerPoint sample.
  for (const [family, fixture, flags] of [
    ["Silkscreen", "Silkscreen-Regular.fntdata", 5],
    ["Poppins", "Poppins-Regular.fntdata", 4],
    ["Jost*", undefined, 1],
  ] as const) {
    const parts = unzipSync(original.pptx);
    const path = Object.keys(parts).find((key) => key.endsWith(".fntdata"))!;
    if (fixture !== undefined) {
      parts[path] = readFileSync(
        new URL(`./assets/fonts/${fixture}`, import.meta.url),
      );
      for (const [name, bytes] of Object.entries(parts)) {
        if (name.endsWith(".xml"))
          parts[name] = strToU8(strFromU8(bytes).replaceAll("Jost*", family));
      }
    } else {
      const bytes = parts[path]!;
      new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(
        12,
        flags,
        true,
      );
    }
    assert.equal(Buffer.from(parts[path]!).readUInt32LE(12), flags);
    if (flags === 5) {
      const bytes = Buffer.from(
        parts[path]!.subarray(0, parts[path]!.length - 16),
      );
      bytes.writeUInt32LE(bytes.length, 0);
      bytes.writeUInt32LE(bytes.readUInt32LE(4) - 16, 4);
      const truncated = await importPptx(zipSync({ ...parts, [path]: bytes }));
      assert.ok(
        truncated.report.diagnostics.some(
          (d) =>
            d.code === "corrupt-part" &&
            d.location.part === path &&
            d.disposition === "omitted",
        ),
      );
      const editable = await validatePptx(
        (await build(truncated.document)).pptx,
      );
      assert.equal(editable.slides[0]?.objects[0]?.text?.text, "ABC");
    }
    const imported = await importPptx(zipSync(parts));
    assert.deepEqual(imported.report.diagnostics, []);
    const page = (await preview(imported.document)).pages[0]!;
    assert.deepEqual(page.errors, []);
    assert.equal("png" in page, false);
    assert.ok(page.svg?.includes("<path"));
    const pngPage = (await previewPng(imported.document)).pages[0]!;
    assert.equal(pngPage.svg, page.svg);
    const pixels = decodePng(pngPage.png!).data;
    assert.ok(pixels.some((value, index) => index % 4 === 0 && value < 100));
    const source = codegen(imported.document, { target: "vanilla" });
    assert.ok(Object.keys(source.files).some((name) => name.endsWith(".ttf")));
    const { file: validated } = await rebuildGeneratedSourceRelocated(source, {
      buildOptions: { embedFonts: "full" },
    });
    assert.deepEqual(validated.errors, []);
    assert.equal(validated.slides[0]?.objects[0]?.text?.text, "ABC");
  }
});
