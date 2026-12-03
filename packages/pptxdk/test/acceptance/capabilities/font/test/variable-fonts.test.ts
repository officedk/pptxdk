import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  build,
  importPptx,
  BuildError,
  fromFontCollection,
  font,
  resolve,
  preview,
  type Font,
} from "@officedk/pptxdk";
import { previewPng } from "@officedk/pptxdk/node";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { decodePng } from "@pptxdk/preview/png";
import { unzipSync } from "fflate";
import { it } from "vitest";

import { buildTestTtc } from "../../../sfnt-test-helpers.ts";

const hebrew = readFileSync(
  new URL("../../../../assets/fonts/NotoSansHebrew.ttf", import.meta.url),
);
const family = "Noto Sans Hebrew Thin";

function weightSlides(
  value: Font,
  weights: readonly number[],
  style: "normal" | "italic" = "normal",
  sample = "שלום",
) {
  return deck({ width: 320, height: 100 }).append(
    ...weights.map((weight) =>
      slide({ id: `w${weight}` }).append(
        text(sample, {
          id: "sample",
          style: {
            fontFamily: value,
            fontWeight: weight,
            fontStyle: style,
            fontSize: 36,
            width: 300,
            height: "auto",
          },
        }),
      ),
    ),
  );
}

it.each(["TTF", "TTC"])(
  "measures and draws three weights from one variable %s declaration",
  async (format) => {
    const weights = [400, 500, 700];
    const doc = weightSlides(
      format === "TTF"
        ? font(family, [{ data: hebrew }])
        : fromFontCollection(buildTestTtc([hebrew]), family),
      weights,
    );
    const resolved = await resolve(doc);
    const svgPainted = await preview(doc);
    const painted = await previewPng(doc);
    let previousWidth = 0;
    let previousInk = 0;
    for (const [index, weight] of weights.entries()) {
      const metrics = resolved.slide(`w${weight}`).get("sample").textMetrics;
      assert.ok(metrics?.status === "measured");
      assert.ok(metrics.content.width > previousWidth);
      previousWidth = metrics.content.width;
      const svgPage = svgPainted.pages[index]!;
      assert.deepEqual(svgPage.errors, []);
      assert.ok(svgPage.svg?.includes("<path"));
      const page = painted.pages[index]!;
      assert.deepEqual(page.errors, []);
      assert.equal(page.svg, svgPage.svg);
      assert.ok(page.png);
      const { data } = decodePng(page.png);
      let ink = 0;
      for (let pixel = 0; pixel < data.length; pixel += 4) {
        if (data[pixel]! < 128 && data[pixel + 3]! > 128) ink++;
      }
      assert.ok(ink > previousInk);
      previousInk = ink;
    }
  },
);

it.each([40, "auto"] as const)(
  "resolves only the font slot used by the text at height %s",
  async (height) => {
    const jost = font("Jost", [
      {
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Italic.ttf",
            import.meta.url,
          ),
        ),
      },
    ]);
    const upright = font(family, [{ data: hebrew }]);
    for (const [sample, latin, ea] of [
      ["A", jost, upright],
      ["—", upright, jost],
      ["±", jost, upright],
    ] as const) {
      const doc = deck({}).append(
        slide({ id: "sample" }).append(
          text(sample, {
            style: {
              width: 160,
              height,
              lang: "zh-CN",
              fontFamily: latin,
              eastAsianFontFamily: ea,
              fontStyle: "italic",
            },
          }),
        ),
      );
      const resolved = await resolve(doc);
      assert.deepEqual(
        resolved.report.fonts.map((face) => face.family),
        ["Jost"],
      );
      const { pptx } = await build(doc, { embedFonts: "full" });
      const xml = new TextDecoder().decode(
        unzipSync(pptx)["ppt/slides/slide1.xml"],
      );
      assert.ok(xml.includes(`<a:latin typeface="${latin.family}" panose=`));
      assert.ok(xml.includes(`<a:ea typeface="${ea.family}" panose=`));
    }
  },
);

it("reports weight and style requests outside the variable face range, including explicitly declared coordinates", async () => {
  for (const [face, weight, style, field] of [
    [{ data: hebrew }, 99, "normal", "style.fontWeight"],
    [{ data: hebrew, weight: 901 }, 400, "normal", "faces.0.weight"],
    [{ data: hebrew }, 500, "italic", "style.fontStyle"],
    [{ data: hebrew, style: "italic" }, 400, "normal", "faces.0.style"],
  ] as const) {
    const doc = weightSlides(font(family, [face]), [weight], style);
    await assert.rejects(
      () => resolve(doc),
      (err: unknown) => {
        assert.ok(err instanceof BuildError);
        const issue = err.diagnostics[0];
        assert.ok(issue?.code === "font-unavailable");
        assert.equal(issue.reason, "style-mismatch");
        assert.equal(
          issue.font.weight,
          "weight" in face ? face.weight : weight,
        );
        assert.equal(issue.font.style, "style" in face ? face.style : style);
        assert.equal(issue.field, field);
        return true;
      },
    );
  }
});

function sfntTables(bytes: Buffer) {
  const tables = new Map<string, Buffer>();
  for (let i = 0; i < bytes.readUInt16BE(4); i++) {
    const record = 12 + i * 16;
    const offset = bytes.readUInt32BE(record + 8);
    tables.set(
      bytes.toString("latin1", record, record + 4),
      bytes.subarray(offset, offset + bytes.readUInt32BE(record + 12)),
    );
  }
  return tables;
}

// Small, original glyf fixtures have weight and italic/slant deltas on A and B,
// plus Chinese family and subfamily records in different Windows Unicode encodings.
it.each(["ital", "slnt"])(
  "embeds and reads back four static slots from a %s-axis font",
  async (axis) => {
    const bytes = readFileSync(
      new URL(
        `../../../../assets/fonts/AxisSample-${axis}.ttf`,
        import.meta.url,
      ),
    );
    const value = font("Axis Sample", [{ data: bytes }]);
    const styles = [
      [500, "normal", "Regular", 64, 0],
      [600, "normal", "Bold", 32, 1],
      [550, "italic", "Italic", 1, 2],
      [650, "italic", "Bold Italic", 33, 3],
    ] as const;
    const doc = deck({ width: 320, height: 120 }).append(
      ...styles.map(([weight, style]) =>
        slide({ id: `w${weight}` }).append(
          text("A", {
            id: "sample",
            style: {
              fontFamily: value,
              fontWeight: weight,
              fontStyle: style,
              width: 240,
              height: 80,
            },
          }),
        ),
      ),
    );
    for (const embedFonts of ["full", "subset"] as const) {
      const { pptx } = await build(doc, { embedFonts });
      const archive = unzipSync(pptx);
      const presentation = new TextDecoder().decode(
        archive["ppt/presentation.xml"],
      );
      assert.match(presentation, /embedTrueTypeFonts="1"/u);
      assert.equal(
        presentation.includes('saveSubsetFonts="1"'),
        embedFonts === "subset",
      );
      const parts = Object.entries(archive).filter(([name]) =>
        name.endsWith(".fntdata"),
      );
      assert.equal(parts.length, 4);
      const seen = new Set<number>();
      for (const [, part] of parts) {
        const eot = Buffer.from(part);
        const sfnt = eot.subarray(-eot.readUInt32LE(4));
        const tables = sfntTables(sfnt);
        assert.ok(tables.has("glyf"));
        assert.ok(!tables.has("fvar") && !tables.has("gvar"));
        assert.equal(
          tables.get("maxp")!.readUInt16BE(4),
          embedFonts === "full" ? 4 : 2,
        );
        const os2 = tables.get("OS/2")!;
        const weight = os2.readUInt16BE(4);
        const slot = styles.find(([w]) => w === weight);
        assert.ok(slot);
        seen.add(weight);
        assert.equal(os2.readUInt16BE(62) & 0x261, slot[3]);
        assert.equal(tables.get("head")!.readUInt16BE(44) & 3, slot[4]);
        let sum = 0;
        for (let i = 0; i < sfnt.length; i += 4)
          sum = (sum + sfnt.readUInt32BE(i)) >>> 0;
        assert.equal(sum, 0xb1b0afba);
        for (let i = 0; i < sfnt.readUInt16BE(4); i++) {
          const record = 12 + i * 16;
          const tag = sfnt.toString("ascii", record, record + 4);
          const offset = sfnt.readUInt32BE(record + 8);
          const length = sfnt.readUInt32BE(record + 12);
          let tableSum = 0;
          for (let at = 0; at < length; at += 4) {
            if (tag !== "head" || at !== 8)
              tableSum = (tableSum + sfnt.readUInt32BE(offset + at)) >>> 0;
          }
          assert.equal(tableSum, sfnt.readUInt32BE(record + 4), tag);
        }
        const name = tables.get("name")!;
        const names = new Map<string, string>();
        for (let i = 0; i < name.readUInt16BE(2); i++) {
          const record = 6 + i * 12;
          if (name.readUInt16BE(record) !== 3) continue;
          const start = name.readUInt16BE(4) + name.readUInt16BE(record + 10);
          names.set(
            `${name.readUInt16BE(record + 2)}/${name.readUInt16BE(record + 4)}/${name.readUInt16BE(record + 6)}`,
            new TextDecoder("utf-16be").decode(
              name.subarray(start, start + name.readUInt16BE(record + 8)),
            ),
          );
        }
        assert.equal(names.get("10/2052/2"), slot[2]);
        assert.equal(names.get("10/2052/4"), `轴样本 ${slot[2]}`);
        // French supplies only a subfamily, so its full name uses the primary family.
        assert.equal(names.get("1/1036/2"), slot[2]);
        assert.equal(names.get("1/1036/4"), `Axis Sample ${slot[2]}`);
        for (const [lang, familyName] of [
          [0x409, "Axis Sample"],
          [0x804, "轴样本"],
        ] as const) {
          assert.equal(names.get(`1/${lang}/1`), familyName);
          assert.equal(names.get(`1/${lang}/2`), slot[2]);
          assert.equal(names.get(`1/${lang}/4`), `${familyName} ${slot[2]}`);
        }
      }
      assert.equal(seen.size, 4);
      const imported = await importPptx(pptx);
      assert.deepEqual(imported.report.diagnostics, []);
      const roundtrip = await resolve(imported.document);
      assert.deepEqual(
        roundtrip.report.fonts
          .filter((f) => f.family === "Axis Sample")
          .map((f) => f.weight)
          .sort((a, b) => a - b),
        [500, 550, 600, 650],
      );
    }
  },
);

it.each(["ital", "slnt"])(
  "rejects upright requests when a %s axis excludes upright coordinates",
  async (axis) => {
    const bytes = readFileSync(
      new URL(
        `../../../../assets/fonts/AxisSample-${axis}.ttf`,
        import.meta.url,
      ),
    );
    const fvar = sfntTables(bytes).get("fvar")!;
    const origin = fvar.readUInt16BE(4) + fvar.readUInt16BE(10);
    assert.equal(fvar.toString("ascii", origin, origin + 4), axis);
    // Model an italic-only file by restricting its fvar range. The fixed text box also validates its face.
    const defaultValue = axis === "ital" ? 1 : -4;
    fvar.writeInt32BE((axis === "ital" ? 1 : -12) * 65536, origin + 4);
    fvar.writeInt32BE(defaultValue * 65536, origin + 8);
    fvar.writeInt32BE(defaultValue * 65536, origin + 12);
    const doc = deck({ width: 320, height: 100 }).append(
      slide({ id: "fixed" }).append(
        text("A", {
          style: {
            width: 80,
            height: 40,
            fontFamily: font("Axis Sample", [{ data: bytes }]),
          },
        }),
      ),
    );
    await assert.rejects(
      () => resolve(doc),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        const issue = error.diagnostics[0];
        assert.ok(issue?.code === "font-unavailable");
        assert.equal(issue.reason, "style-mismatch");
        assert.equal(issue.font.style, "normal");
        return true;
      },
    );
  },
);

it.each(["subset", "full"] as const)(
  "rejects two different regular weights for %s embedding",
  async (embedFonts) => {
    const doc = weightSlides(font(family, [{ data: hebrew }]), [400, 500]);
    await assert.rejects(
      () => build(doc, { embedFonts }),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        const issue = error.diagnostics[0];
        assert.ok(issue?.code === "font-unavailable");
        assert.equal(issue.reason, "not-embeddable");
        assert.match(issue.message, /regular.*four slots/i);
        return true;
      },
    );
  },
);

it.each(["ital", "slnt"])(
  "draws distinct upright and italic outlines at the same weight using %s",
  async (axis) => {
    const bytes = readFileSync(
      new URL(
        `../../../../assets/fonts/AxisSample-${axis}.ttf`,
        import.meta.url,
      ),
    );
    const value = font("Axis Sample", [{ data: bytes }]);
    const normalSvg = await preview(weightSlides(value, [500], "normal", "A"));
    const italicSvg = await preview(weightSlides(value, [500], "italic", "A"));
    assert.deepEqual(normalSvg.pages[0]?.errors, []);
    assert.deepEqual(italicSvg.pages[0]?.errors, []);
    assert.notEqual(normalSvg.pages[0]?.svg, italicSvg.pages[0]?.svg);
    const normal = await previewPng(weightSlides(value, [500], "normal", "A"));
    const italic = await previewPng(weightSlides(value, [500], "italic", "A"));
    assert.deepEqual(normal.pages[0]?.errors, []);
    assert.deepEqual(italic.pages[0]?.errors, []);
    assert.ok(normal.pages[0]?.png && italic.pages[0]?.png);
    const uprightPixels = decodePng(normal.pages[0].png);
    const italicPixels = decodePng(italic.pages[0].png);
    assert.notDeepEqual(uprightPixels.data, italicPixels.data);
  },
);

it("matches separate upright and italic variable sources, including a file with no weight axis", async () => {
  const upright = readFileSync(
    new URL("../../../../assets/fonts/AxisSample-ital.ttf", import.meta.url),
  );
  const tables = sfntTables(upright);
  const axes = tables.get("fvar")!;
  // Rename the two custom axes to exercise the file's OS/2 selection and weight.
  const offset = axes.readUInt16BE(4);
  axes.write("XWGT", offset, "ascii");
  axes.write("XITA", offset + axes.readUInt16BE(10), "ascii");
  const italic = Buffer.from(upright);
  sfntTables(italic).get("OS/2")!.writeUInt16BE(1, 62);
  const value = font("Axis Sample", [{ data: upright }, { data: italic }]);
  for (const style of ["normal", "italic"] as const) {
    const doc = weightSlides(value, [400], style, "A");
    assert.deepEqual((await preview(doc)).pages[0]?.errors, []);
    await assert.rejects(
      () => resolve(weightSlides(value, [500], style, "A")),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        assert.match(error.message, /weight 500/);
        return true;
      },
    );
  }
});

it.each(["CFF2", "COLR", "EBDT"])(
  "rejects a variable source advertising %s outlines or bitmap data",
  async (tag) => {
    const bytes = Buffer.from(hebrew);
    for (let i = 0; i < bytes.readUInt16BE(4); i++) {
      const record = 12 + i * 16;
      if (bytes.toString("ascii", record, record + 4) === "STAT") {
        bytes.write(tag, record, "ascii");
        break;
      }
    }
    assert.ok(sfntTables(bytes).has(tag));
    await assert.rejects(
      () => resolve(weightSlides(font(family, [{ data: bytes }]), [500])),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        const issue = error.diagnostics[0];
        assert.ok(issue?.code === "font-unavailable");
        assert.equal(issue.reason, "unsupported-format");
        return true;
      },
    );
  },
);
