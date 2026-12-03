import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";

import { BuildError, emit } from "@officedk/pptxdk";
import { paintPng, resolve } from "@officedk/pptxdk/node";
import { paint } from "@officedk/pptxdk/preview";
import {
  deck,
  font,
  fromFontCollection,
  slide,
  text,
  type Font,
} from "@officedk/pptxdk/vanilla";
import { unzipSync } from "fflate";

const fonts = join(process.env.SystemRoot!, "Fonts");
function sample(
  family: string | Font,
  content: string,
  weight = 400,
  italic = false,
) {
  return deck({
    width: 240,
    height: 140,
    theme: { fonts: { minor: family } },
  }).append(
    slide({ id: "native" }).append(
      text(content, {
        style: {
          width: 115,
          fontSize: 20,
          fontWeight: weight,
          fontStyle: italic ? "italic" : "normal",
        },
      }),
    ),
  );
}

for (const [family, content, filename, weight, italic] of [
  ["Arial", "Arial “Hello” World", "arial.ttf", 400, false],
  ["Arial", "Arial Bold Italic", "arialbi.ttf", 700, true],
  // Microsoft YaHei UI is member 1 of msyh.ttc, following Microsoft YaHei.
  ["Microsoft YaHei UI", "中文“引号”换行", "msyh.ttc", 400, false],
] as const) {
  const file = await readFile(join(fonts, filename));
  const explicit = filename.endsWith(".ttc")
    ? fromFontCollection(file, family)
    : font(family, [{ data: file }]);
  const local = await resolve(sample(family, content, weight, italic), {
    useSystemFonts: true,
  });
  const provided = await resolve(sample(explicit, content, weight, italic));
  assert.deepEqual(
    local.report.fonts.map((f) => [f.family, f.weight, f.style, f.hasResource]),
    [[family, weight, italic ? "italic" : "normal", true]],
  );
  const metrics = local.report.slides[0]!.objects[0]!.textMetrics;
  assert.equal(metrics?.status, "measured");
  assert.deepEqual(metrics, provided.report.slides[0]!.objects[0]!.textMetrics);
  const svgPage = (await paint(local)).pages[0]!;
  assert.deepEqual(svgPage.errors, []);
  assert(svgPage.svg?.includes("<svg"));
  assert.equal(svgPage.svg, (await paint(provided)).pages[0]!.svg);
  const page = (await paintPng(local)).pages[0]!;
  assert.deepEqual(page.errors, []);
  assert(page.png?.byteLength);
  assert.deepEqual(page.png, (await paintPng(provided)).pages[0]!.png);

  for (const embedFonts of ["full", "subset"] as const) {
    const files = unzipSync((await emit(local, { embedFonts })).pptx);
    const expected = unzipSync((await emit(provided, { embedFonts })).pptx);
    const parts = Object.keys(files).filter((name) =>
      name.endsWith(".fntdata"),
    );
    assert.equal(parts.length, 1);
    assert.deepEqual(files[parts[0]!], expected[parts[0]!]);
  }
}

for (const [family, weight, italic] of [
  ["Arial", 450, false],
  ["Microsoft YaHei UI", 400, true],
  ["Missing 字体 '$() 07", 400, false],
] as const) {
  await assert.rejects(
    resolve(sample(family, "Text", weight, italic), { useSystemFonts: true }),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics.some(
        (d) =>
          d.code === "font-unavailable" &&
          d.reason === "missing-resource" &&
          d.font.family === family &&
          d.font.weight === weight &&
          d.font.style === (italic ? "italic" : "normal"),
      ),
  );
}

const forbidden = await resolve(
  sample(font("Arial", [], { embeddable: false }), "Text"),
  { useSystemFonts: true },
);
assert.deepEqual((await paint(forbidden)).pages[0]!.errors, []);
const unembedded = unzipSync((await emit(forbidden)).pptx);
assert(!Object.keys(unembedded).some((name) => name.endsWith(".fntdata")));
for (const embedFonts of ["full", "subset"] as const) {
  await assert.rejects(
    emit(forbidden, { embedFonts }),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics.some(
        (d) =>
          d.code === "font-unavailable" &&
          d.reason === "not-embeddable" &&
          d.font.family === "Arial",
      ),
  );
}
