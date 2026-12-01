import assert from "node:assert/strict";

import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  cell,
  notes,
  row,
  shape,
  table,
  dateTime,
  deck,
  defineSlideLayout,
  linearGradient,
  paragraph,
  radialGradient,
  section,
  slide,
  slideLayout,
  slideMaster,
  slideNumber,
  span,
  sub,
  sup,
  text,
} from "#/document/document.ts";
import { createImporter, createResolver, emit } from "#/document/stages.ts";
import { CommonContainer, DeckContainer } from "#/kernel/document.ts";
import { BuildError, masterTextStylesSchema } from "#/kernel/index.ts";

describe("text capability codegen", () => {
  it("validates paragraph and run style fields at the author node in resolve and both codegen targets", async () => {
    const resolve = createResolver(documentCapabilities);
    const generate = createCodegen(documentCapabilities);
    for (const [style, field] of [
      [{ marginLeft: -0.00001 }, "marginLeft"],
      [{ marginLeft: 51_206_401 / 9525 }, "marginLeft"],
      [{ marginLeft: 10_600 }, "marginLeft"],
      [{ indent: -51_206_400.5 / 9525 }, "indent"],
      [{ indent: 51_206_400.5 / 9525 }, "indent"],
      [{ indent: -51_206_401 / 9525 }, "indent"],
      [{ indent: 51_206_401 / 9525 }, "indent"],
      [{ marginLeft: Infinity }, "marginLeft"],
      [{ indent: NaN }, "indent"],
      [{ marginLeft: "20" }, "marginLeft"],
      [{ indent: "20" }, "indent"],
      [{ list: { type: "bullet", character: "\u0000" } }, "list.character"],
      [{ baselineShift: "0%" }, "baselineShift"],
    ] as const) {
      const isRun = field === "baselineShift";
      const p = isRun
        ? paragraph(span("item", { id: "run", style: style as never }), {
            id: "p",
          })
        : paragraph("item", { id: "p", style: style as never });
      const doc = deck({ width: 960, height: 540 }).append(
        slide({ id: "s" }).append(
          text([p], { id: "t", style: { width: 200, height: 50 } }),
        ),
      );
      const path =
        "deck/slide[s]/text[t]/paragraph[p]" + (isRun ? "/span[run]" : "");
      await assert.rejects(resolve(doc), (error: unknown) => {
        assert(error instanceof BuildError);
        const diagnostic = error.diagnostics[0];
        assert.ok(diagnostic && "field" in diagnostic);
        assert.equal(diagnostic.path, path);
        assert.equal(diagnostic.field, `style.${field}`);
        return true;
      });
      for (const target of ["react", "vanilla"] as const) {
        assert.throws(
          () => generate(doc, { target }),
          (error: unknown) => {
            assert(error instanceof CodegenError);
            assert.equal(error.diagnostics[0]?.path, `${path}@style.${field}`);
            return true;
          },
        );
      }
    }
  });

  it("locates invalid paragraph geometry inside shapes, table cells, and notes", async () => {
    const resolve = createResolver(documentCapabilities);
    const invalid = () =>
      paragraph("item", { id: "p", style: { indent: Infinity } });
    for (const [host, hostPath] of [
      [
        shape([invalid()], { id: "shape", style: { width: 200, height: 50 } }),
        "shape[shape]",
      ],
      [
        table({ id: "table", columns: [200] }).append(
          row({ id: "r" }).append(cell([invalid()], { id: "c" })),
        ),
        "table[table]/row[r]/cell[c]",
      ],
      [notes([invalid()]), "notes[1]"],
    ] as const) {
      const doc = deck({ width: 960, height: 540 }).append(
        slide({ id: "s" }).append(host),
      );
      await assert.rejects(resolve(doc), (error: unknown) => {
        assert(error instanceof BuildError);
        const diagnostic = error.diagnostics[0];
        assert.ok(diagnostic && "field" in diagnostic);
        assert.equal(diagnostic.path, `deck/slide[s]/${hostPath}/paragraph[p]`);
        assert.equal(diagnostic.field, "style.indent");
        return true;
      });
    }
  });

  it("writes legal paragraph bounds and the same rounded hanging indent on a paragraph and placeholder level", async () => {
    const resolve = createResolver(documentCapabilities);
    const generate = createCodegen(documentCapabilities);
    const doc = deck({ width: 960, height: 540 }).append(
      slideMaster({
        textStyles: {
          bodyStyle: { 1: { indent: -1.5, marginLeft: 8, align: "right" } },
        },
      }).append(slideLayout({})),
      slide({ id: "s" }).append(
        text(
          [
            paragraph("rounded", {
              style: { marginLeft: 51_206_400.4 / 9525, indent: -1.5 },
            }),
            paragraph("minimum", {
              style: { marginLeft: 0, indent: -51_206_400.4 / 9525 },
            }),
            paragraph("maximum", { style: { marginLeft: 5376, indent: 5376 } }),
            paragraph("zero", { style: { indent: 0 } }),
            paragraph("large", {
              style: { list: { type: "number" }, fontSize: "4000pt" },
            }),
          ],
          { style: { width: 200, height: 60 } },
        ),
      ),
    );
    for (const target of ["react", "vanilla"] as const)
      generate(doc, { target });
    const parts = unzipSync((await emit(await resolve(doc))).pptx);
    const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
    assert.match(slideXml, /<a:pPr[^>]*marL="51206400" indent="-14288"/u);
    assert.match(slideXml, /<a:pPr[^>]*marL="0" indent="-51206400"/u);
    assert.match(slideXml, /<a:pPr[^>]*marL="51206400" indent="51206400"/u);
    assert.match(slideXml, /<a:pPr[^>]*indent="0"/u);
    assert.match(slideXml, /<a:pPr[^>]*marL="51206400" indent="-51206400"/u);
    const masterPart = "ppt/slideMasters/slideMaster1.xml";
    const masterXml = strFromU8(parts[masterPart]!);
    assert.match(masterXml, /marL="76200" indent="-14288"/u);

    parts[masterPart] = strToU8(
      masterXml.replace(
        'marL="76200" indent="-14288"',
        'marL="51206401" indent="-51206401"',
      ),
    );
    const imported = await createImporter(documentCapabilities)(zipSync(parts));
    const omitted = imported.report.diagnostics.filter(
      (d) => d.code === "invalid-xml-value" && d.location.part === masterPart,
    );
    assert.deepEqual(
      new Set(omitted.map((d) => d.location.xpath?.split("/").at(-1))),
      new Set(["@indent", "@marL"]),
    );
    assert(imported.document instanceof DeckContainer);
    const master = imported.document.masters[0]!;
    assert.deepEqual(
      masterTextStylesSchema.parse(master.props["textStyles"]).bodyStyle?.[1],
      { align: "right" },
    );
    for (const target of ["react", "vanilla"] as const)
      generate(imported.document, { target });
    await emit(await resolve(imported.document));
  });

  it("generates vanilla and react source for text, paragraph, span, and slide-number including lists, links, empty paragraphs, and whitespace", () => {
    const doc = deck({ width: 960, height: 540 }).append(
      section({ name: "Intro" }).append(
        slide({ id: "s1" }).append(
          text("Simple heading", {
            id: "heading",
            link: { url: "https://example.com/docs" },
            style: {
              position: "absolute",
              left: 48,
              top: 40,
              width: 400,
              height: 48,
              fontSize: 24,
              fontWeight: "bold",
              color: "#111827",
            },
          }),
          text(
            [
              paragraph(
                [
                  span("Bold ", { style: { fontWeight: "bold" } }),
                  span("tail\nline", {
                    style: { fontStyle: "italic", color: "#DC2626" },
                  }),
                  span(" end"),
                  sup("2", { style: { fontWeight: "bold" } }),
                  sub("i"),
                  span("shift", { style: { baselineShift: "15%" } }),
                ],
                { style: { align: "left" } },
              ),
              paragraph(),
              paragraph(
                ["Page ", slideNumber({ style: { fontWeight: "bold" } })],
                {
                  style: {
                    list: {
                      type: "number",
                      style: "arabicPeriod",
                      startAt: 5,
                      level: 2,
                    },
                  },
                },
              ),
              paragraph("Custom bullet", {
                style: {
                  list: { type: "bullet", character: "+", level: 1 },
                },
              }),
            ],
            {
              id: "body",
              link: { id: "s2" },
              style: {
                position: "absolute",
                left: 48,
                top: 110,
                width: 400,
                height: 120,
              },
            },
          ),
        ),
        slide({ id: "s2" }).append(
          text(["Home ", slideNumber()], {
            id: "home-link",
            link: { action: "home" },
            style: {
              position: "absolute",
              left: 48,
              top: 40,
              width: 200,
              height: 40,
            },
          }),
        ),
      ),
    );

    const generate = createCodegen(documentCapabilities);

    const vanilla = generate(doc, { target: "vanilla" });
    const vanillaSource = vanilla.files[vanilla.entry] as string;
    assert.match(vanillaSource, /text\(\s*"Simple heading",\s*\{/u);
    assert.match(
      vanillaSource,
      /link: \{ url: "https:\/\/example\.com\/docs" \}/u,
    );
    assert.match(vanillaSource, /link: \{ id: "s2" \}/u);
    assert.match(vanillaSource, /link: \{ action: "home" \}/u);
    assert.match(vanillaSource, /paragraph\(/u);
    assert.match(vanillaSource, /style: \{ align: "left" \}/u);
    assert.match(
      vanillaSource,
      /span\("Bold ", \{ style: \{ fontWeight: "bold" \} \}\)/u,
    );
    assert.match(
      vanillaSource,
      /span\("tail\\nline",\s*\{\s*style: \{ fontStyle: "italic", color: "#DC2626" \}/u,
    );
    assert.match(vanillaSource, /paragraph\(\)/u);
    assert.match(
      vanillaSource,
      /slideNumber\(\{ style: \{ fontWeight: "bold" \} \}\)/u,
    );
    assert.match(vanillaSource, /slideNumber\(\)/u);
    assert.match(vanillaSource, /startAt: 5/u);
    assert.match(vanillaSource, /character: "\+"/u);
    assert.match(
      vanillaSource,
      /sup\("2", \{ style: \{ fontWeight: "bold" \} \}\)/u,
    );
    assert.match(vanillaSource, /sub\("i"\)/u);
    assert.match(
      vanillaSource,
      /span\("shift", \{ style: \{ baselineShift: "15%" \} \}\)/u,
    );

    const react = generate(doc, { target: "react" });
    const reactSource = react.files[react.entry] as string;
    assert.match(reactSource, /<Text[\s\S]*?>\s*Simple heading\s*<\/Text>/u);
    assert.match(
      reactSource,
      /<Sup style=\{\{ fontWeight: "bold" \}\}>2<\/Sup>/u,
    );
    assert.match(reactSource, /<Sub>i<\/Sub>/u);
    assert.match(
      reactSource,
      /<Span style=\{\{ baselineShift: "15%" \}\}>shift<\/Span>/u,
    );
    assert.match(
      reactSource,
      /<Span style=\{\{ fontWeight: "bold" \}\}>\{"Bold "\}<\/Span>/u,
    );
    assert.match(reactSource, /\{"tail\\nline"\}/u);
    assert.match(reactSource, /<Span>\{" end"\}<\/Span>/u);
    assert.match(reactSource, /<P \/>/u);
    assert.match(
      reactSource,
      /<SlideNumber style=\{\{ fontWeight: "bold" \}\} \/>/u,
    );
    assert.match(reactSource, /<SlideNumber \/>/u);
    assert.match(reactSource, /link=\{\{ action: "home" \}\}/u);
  });

  it("rejects invalid rich-text children and unsupported props with CodegenError and exact paths", () => {
    const generate = createCodegen(documentCapabilities);

    const badSlideNum = new CommonContainer("slide-number", "slide-number", {
      id: "sn1",
      // @ts-expect-error Exercise invalid placement supplied at runtime.
    }).append(paragraph("illegal"));
    const badSlideNumDeck = deck().append(
      slide({ id: "s1" }).append(
        text([paragraph([badSlideNum])], {
          id: "t1",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 100,
            height: 40,
          },
        }),
      ),
    );
    assert.throws(
      () => generate(badSlideNumDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[1]/slide-number[sn1]",
    );

    const nestedParagraphDeck = deck().append(
      slide({ id: "s1" }).append(
        text(
          // @ts-expect-error Exercise invalid placement supplied at runtime.
          [paragraph([paragraph("nested", { id: "inner" })], { id: "outer" })],
          {
            id: "t1",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 100,
              height: 40,
            },
          },
        ),
      ),
    );
    assert.throws(
      () => generate(nestedParagraphDeck, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[outer]/paragraph[inner]",
    );

    const badSpanPropDeck = deck().append(
      slide({ id: "s1" }).append(
        text(
          [
            paragraph([
              span("x", { id: "sp1", align: "left" } as unknown as Record<
                string,
                unknown
              >),
            ]),
          ],
          {
            id: "t1",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 100,
              height: 40,
            },
          },
        ),
      ),
    );
    assert.throws(
      () => generate(badSpanPropDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[1]/span[sp1]@align",
    );

    const badDateTimeFormatDeck = deck().append(
      slide({ id: "s1" }).append(
        text(
          [
            paragraph([
              dateTime({
                id: "dt1",
                format: "invalid-format" as never,
              }),
            ]),
          ],
          {
            id: "t1",
            style: { width: 100, height: 40 },
          },
        ),
      ),
    );
    assert.throws(
      () => generate(badDateTimeFormatDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[1]/date-time[dt1]@format",
    );
  });

  it("resolves, emits, and generates source for UTC DateTime fields, text gradients, and textStroke including placeholder 'none' resets", async () => {
    const layout = defineSlideLayout({
      id: "fxLayout",
      name: "FX Layout",
      placeholders: {
        body: {
          type: "body",
          idx: 1,
          style: {
            left: 40,
            top: 40,
            width: 300,
            height: 80,
            color: linearGradient(90, "#FF0000", "#0000FF"),
            textStroke: { color: "#008000", width: 2 },
          },
        },
      },
    });
    const doc = deck({ width: 960, height: 540 }).append(
      slideMaster({ id: "m1" }).append(slideLayout(layout)),
      slide({ id: "s1", layout }).append(
        text(
          [
            paragraph([
              dateTime({
                id: "dtUtc",
                format: "datetime1",
                style: {
                  color: radialGradient("#F59E0B", "#7C3AED"),
                  textStroke: { color: "#111827", width: 1.5, style: "dashed" },
                },
              }),
              " UTC",
            ]),
          ],
          {
            id: "bodyFill",
            placeholder: "body",
            style: { color: "#0F172A", textStroke: "none" },
          },
        ),
      ),
    );

    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(doc, {
      referenceDate: "2007-10-13T01:28:34+09:00",
    });
    assert.equal(resolution.slide("s1").get("bodyFill").text, "10/12/2007 UTC");

    const { pptx } = await emit(resolution);
    const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
    assert.match(slideXml, /<a:fld\b[^>]*type="datetime1"/u);
    assert.match(slideXml, /<a:gradFill\b/u);
    assert.match(slideXml, /<a:ln><a:noFill\/><\/a:ln>/u);

    const generate = createCodegen(documentCapabilities);
    const vanillaSource = generate(doc, { target: "vanilla" }).files[
      "deck.ts"
    ] as string;
    assert.match(vanillaSource, /radialGradient\(/u);
    assert.match(vanillaSource, /textStroke: "none"/u);
    assert.match(vanillaSource, /dateTime\(\s*\{/u);
  });
});
