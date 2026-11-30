import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  emit,
  importPptx,
  resolve,
  BuildError,
  build,
  defineSlideLayout,
  font,
} from "@officedk/pptxdk";
import { preview } from "@officedk/pptxdk/preview";
import {
  Box,
  Cell,
  Chart,
  Deck,
  Image,
  P,
  Row,
  Slide,
  SlideLayout,
  SlideMaster,
  Span,
  Table,
  Text,
  expandDocument,
} from "@officedk/pptxdk/react";
import {
  CommonNode,
  DeckContainer,
  SlideContainer,
  box,
  cell,
  chart,
  deck,
  image,
  paragraph,
  placeholder,
  row,
  slide,
  slideLayout,
  slideMaster,
  slideNumber,
  span,
  table,
  text,
  type PlaceholderMap,
  type TextNode,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";
import { Suspense, type ReactNode, use, useEffect, useState } from "react";
import { describe, it } from "vitest";

const jostBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);
const jostBoldBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-700-Bold.ttf", import.meta.url)),
);
const jostFont = font("Jost*", [
  { weight: 400, data: jostBytes },
  { weight: 700, data: jostBoldBytes },
]);
const tinyPng = new Uint8Array(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/n1sAAAAASUVORK5CYII=",
    "base64",
  ),
);

const sectionLayout = defineSlideLayout({
  id: "section",
  name: "Section",
  type: "title",
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 64,
        top: 48,
        width: 832,
        height: 72,
        fontFamily: jostFont,
        fontSize: "32pt",
        color: "#0F172A",
      },
    },
    body: {
      type: "body",
      idx: 1,
      style: {
        position: "absolute",
        left: 64,
        top: 148,
        width: 832,
        height: 300,
        fontFamily: jostFont,
        fontSize: "18pt",
        color: "#334155",
      },
    },
  },
});

const heroPictureLayout = defineSlideLayout({
  id: "hero-pic",
  name: "Hero Picture",
  type: "picTx",
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 40,
        top: 32,
        width: 400,
        height: 64,
        fontFamily: jostFont,
        fontSize: "24pt",
      },
    },
    hero: {
      type: "pic",
      idx: 1,
      style: {
        position: "absolute",
        left: 480,
        top: 40,
        width: 400,
        height: 360,
      },
    },
  },
});

const contentMatrixLayout = defineSlideLayout({
  id: "content-matrix",
  name: "Content Matrix",
  type: "cust",
  placeholders: {
    picSlot: {
      type: "pic",
      idx: 10,
      style: {
        position: "absolute",
        left: 40,
        top: 40,
        width: 200,
        height: 140,
      },
    },
    tableSlot: {
      type: "tbl",
      idx: 11,
      style: {
        position: "absolute",
        left: 260,
        top: 40,
        width: 300,
        height: 140,
      },
    },
    chartSlot: {
      type: "chart",
      idx: 12,
      style: {
        position: "absolute",
        left: 580,
        top: 40,
        width: 320,
        height: 180,
      },
    },
    genericSlot: {
      type: "content",
      idx: 13,
      style: {
        position: "absolute",
        left: 40,
        top: 220,
        width: 400,
        height: 220,
      },
    },
  },
});

const sampleChartGroups = [
  {
    kind: "column" as const,
    data: { kind: "shared-categories" as const, categories: ["Q1", "Q2"] },
    series: [{ name: "Sales", values: [12, 18] }],
  },
];

function SectionSlide(props: {
  readonly id: string;
  readonly heading: string;
  readonly summary: string;
  readonly children?: ReactNode;
}) {
  return (
    <Slide
      id={props.id}
      layout={sectionLayout}
      placeholders={{
        title: props.heading,
        body: props.summary,
      }}
    >
      {props.children}
    </Slide>
  );
}

describe("typed text placeholders and style inheritance", () => {
  it("infers placeholder keys and content types without explicit generics in TSX and vanilla, supports free coexistence and wrapper components", async () => {
    const jsxTree = (
      <Deck width={960} height={540}>
        <SlideMaster id="m1" name="Brand">
          <SlideLayout layout={sectionLayout} />
        </SlideMaster>
        <SectionSlide id="s1" heading="Q3 Overview" summary="Revenue grew 22%">
          <Text
            id="free-note"
            style={{
              position: "absolute",
              left: 64,
              top: 470,
              width: 400,
              height: 32,
              fontFamily: jostFont,
              fontSize: "12pt",
              color: "#64748B",
            }}
          >
            Free canvas note
          </Text>
        </SectionSlide>
        <Slide
          id="s2"
          layout={sectionLayout}
          placeholders={{
            title: <Text style={{ color: "#1D4ED8" }}>Custom JSX Title</Text>,
            body: [
              <P key="p1">
                First <Span style={{ fontWeight: "bold" }}>bullet</Span>
              </P>,
            ],
          }}
        />
      </Deck>
    );

    const s1Vanilla = slide({
      id: "s1",
      layout: sectionLayout,
      placeholders: {
        title: "Q3 Overview",
        body: "Revenue grew 22%",
      },
    }).append(
      text("Free canvas note", {
        id: "free-note",
        style: {
          position: "absolute",
          left: 64,
          top: 470,
          width: 400,
          height: 32,
          fontFamily: jostFont,
          fontSize: "12pt",
          color: "#64748B",
        },
      }),
    );

    const s2Vanilla = slide({
      id: "s2",
      layout: sectionLayout,
      placeholders: {
        title: text("Custom JSX Title", { style: { color: "#1D4ED8" } }),
        body: [
          paragraph([
            "First ",
            span("bullet", { style: { fontWeight: "bold" } }),
          ]),
        ],
      },
    });

    const vanillaDeck = deck({ width: 960, height: 540 }).append(
      slideMaster({ id: "m1", name: "Brand" }).append(
        slideLayout(sectionLayout),
      ),
      s1Vanilla,
      s2Vanilla,
    );

    const titleNode = s1Vanilla.placeholder("title") as TextNode | undefined;
    assert.ok(titleNode !== undefined);
    assert.equal(titleNode.props["placeholder"], "title");

    const jsxBuilt = await build(jsxTree);
    const vanillaBuilt = await build(vanillaDeck);
    assert.deepEqual(jsxBuilt.report, vanillaBuilt.report);

    const jsxPreview = await preview(jsxTree);
    assert.deepEqual(jsxPreview.pages[0]?.errors, []);
    assert.deepEqual(jsxPreview.pages[0]?.placeholders, []);
    assert.deepEqual(jsxPreview.pages[1]?.errors, []);
    assert.deepEqual(jsxPreview.pages[1]?.placeholders, []);

    const validated = await validatePptx(vanillaBuilt.pptx);
    assert.deepEqual(validated.errors, []);
    assert.equal(validated.slides[0]?.objects.length, 3);
    assert.equal(validated.slides[0]?.objects[0]?.text?.text, "Q3 Overview");
    assert.equal(
      validated.slides[0]?.objects[1]?.text?.text,
      "Revenue grew 22%",
    );
    assert.equal(
      validated.slides[0]?.objects[2]?.text?.text,
      "Free canvas note",
    );
  });

  it("enforces compile-time checks for misspelled keys, wrong content types, and missing layout", () => {
    const checkTypeErrors = () => {
      void (
        <Slide
          id="bad-key-jsx"
          layout={sectionLayout}
          // @ts-expect-error -- misspelled placeholder key must fail tsc
          placeholders={{ titel: "Typo" }}
        />
      );
      void (
        <Slide
          id="bad-type-jsx"
          layout={sectionLayout}
          // @ts-expect-error -- non-text ImageNode is invalid in title placeholder
          placeholders={{ title: image({ src: tinyPng }) }}
        />
      );
      void (
        <Slide
          id="bad-pic-jsx"
          layout={heroPictureLayout}
          // @ts-expect-error -- TextNode or string is invalid in pic placeholder
          placeholders={{ hero: "Not an image" }}
        />
      );
      void (
        <Slide
          id="bad-pic-textnode-jsx"
          layout={heroPictureLayout}
          // @ts-expect-error -- TextNode is invalid in pic placeholder
          placeholders={{ hero: text("Not an image") }}
        />
      );
      void (
        <Slide
          id="bad-tbl-key-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- misspelled table placeholder key must fail tsc
          placeholders={{ tablSlot: <Table columns={[100]} /> }}
        />
      );
      void (
        <Slide
          id="bad-tbl-text-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- string text content is invalid in tbl placeholder
          placeholders={{ tableSlot: "Not a table" }}
        />
      );
      void (
        <Slide
          id="bad-tbl-textnode-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- TextNode is invalid in tbl placeholder
          placeholders={{ tableSlot: text("Not a table") }}
        />
      );
      void (
        <Slide
          id="bad-chart-img-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- ImageNode is invalid in chart placeholder
          placeholders={{ chartSlot: image({ src: tinyPng }) }}
        />
      );
      void (
        <Slide
          id="bad-chart-text-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- string text content is invalid in chart placeholder
          placeholders={{ chartSlot: "Not a chart" }}
        />
      );
      void (
        <Slide
          id="bad-title-chart-jsx"
          layout={sectionLayout}
          // @ts-expect-error -- ChartNode is invalid in title placeholder
          placeholders={{ title: chart({ groups: sampleChartGroups }) }}
        />
      );
      void (
        <Slide
          id="missing-layout-jsx"
          // @ts-expect-error -- placeholders cannot be supplied without layout
          placeholders={{ title: "No layout" }}
        />
      );

      slide({
        id: "bad-key-vanilla",
        layout: sectionLayout,
        // @ts-expect-error -- misspelled placeholder key must fail tsc
        placeholders: { titel: "Typo" },
      });
      slide({
        id: "bad-type-vanilla",
        layout: sectionLayout,
        // @ts-expect-error -- ImageNode is invalid in title placeholder
        placeholders: { title: image({ src: tinyPng }) },
      });
      slide({
        id: "bad-pic-vanilla",
        layout: heroPictureLayout,
        // @ts-expect-error -- string is invalid in pic placeholder
        placeholders: { hero: "Not an image" },
      });
      slide({
        id: "bad-pic-textnode-vanilla",
        layout: heroPictureLayout,
        // @ts-expect-error -- TextNode is invalid in pic placeholder
        placeholders: { hero: text("Not an image") },
      });
      slide({
        id: "bad-tbl-vanilla",
        layout: contentMatrixLayout,
        // @ts-expect-error -- ImageNode is invalid in tbl placeholder
        placeholders: { tableSlot: image({ src: tinyPng }) },
      });
      slide({
        id: "bad-chart-vanilla",
        layout: contentMatrixLayout,
        // @ts-expect-error -- TableNode is invalid in chart placeholder
        placeholders: { chartSlot: table({ columns: [100] }) },
      });
      slide({
        id: "missing-layout-vanilla",
        // @ts-expect-error -- placeholders cannot be supplied without layout
        placeholders: { title: "No layout" },
      });
      void sampleChartGroups;
    };
    void checkTypeErrors;
    assert.ok(true);
  });

  it("enforces 3-way 32pt differential OOXML emission, layout 32pt->36pt cascade, fontSize undefined clearing, and single-slide box widening", async () => {
    const headingLayout = defineSlideLayout({
      id: "heading-32",
      name: "Heading 32pt",
      type: "title",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 64,
            top: 48,
            width: 480,
            height: 64,
            fontFamily: jostFont,
            fontSize: "32pt",
            color: "#1E293B",
          },
        },
      },
    });

    const jsxTree = (
      <Deck width={960} height={540}>
        <SlideMaster id="m-32" name="Brand 32" preserve>
          <SlideLayout layout={headingLayout} />
        </SlideMaster>
        <Slide
          id="s-inherited"
          layout={headingLayout}
          placeholders={{ title: "Inherited 32pt" }}
        >
          <Text
            id="free-32"
            style={{
              position: "absolute",
              left: 64,
              top: 140,
              width: 400,
              height: 56,
              fontFamily: jostFont,
              fontSize: "32pt",
              color: "#475569",
            }}
          >
            Free 32pt
          </Text>
        </Slide>
        <Slide
          id="s-override"
          layout={headingLayout}
          placeholders={{
            title: (
              <Text style={{ fontSize: "32pt", color: "#CC0000" }}>
                Explicit 32pt
              </Text>
            ),
          }}
        />
      </Deck>
    );

    const vanillaTree = deck({ width: 960, height: 540 }).append(
      slideMaster({ id: "m-32", name: "Brand 32", preserve: true }).append(
        slideLayout(headingLayout),
      ),
      slide({
        id: "s-inherited",
        layout: headingLayout,
        placeholders: { title: "Inherited 32pt" },
      }).append(
        text("Free 32pt", {
          id: "free-32",
          style: {
            position: "absolute",
            left: 64,
            top: 140,
            width: 400,
            height: 56,
            fontFamily: jostFont,
            fontSize: "32pt",
            color: "#475569",
          },
        }),
      ),
      slide({
        id: "s-override",
        layout: headingLayout,
        placeholders: {
          title: text("Explicit 32pt", {
            style: { fontSize: "32pt", color: "#CC0000" },
          }),
        },
      }),
    );

    const built = await build(jsxTree, { embedFonts: "subset" });
    const builtVanilla = await build(vanillaTree, { embedFonts: "subset" });
    assert.deepEqual(built.report, builtVanilla.report);

    const zipEntries = unzipSync(built.pptx);
    const slide1Xml = strFromU8(zipEntries["ppt/slides/slide1.xml"]!);
    const slide2Xml = strFromU8(zipEntries["ppt/slides/slide2.xml"]!);
    const slide1TitleSp = slide1Xml.split("<p:sp>")[1] ?? "";
    const slide1FreeSp = slide1Xml.split("<p:sp>")[2] ?? "";
    assert.match(slide1TitleSp, /<p:spPr\/>/u);
    assert.doesNotMatch(slide1TitleSp, /sz="3200"/u);
    assert.doesNotMatch(slide1TitleSp, /val="1E293B"/u);
    assert.match(slide1FreeSp, /sz="3200"/u);

    // Slide 2 declares explicit 32pt + crimson #CC0000, so BOTH must be emitted even though 32pt equals layout 32pt.
    assert.match(slide2Xml, /<p:spPr\/>/u);
    assert.match(slide2Xml, /sz="3200"/u);
    assert.match(slide2Xml, /val="CC0000"/u);

    // Import and mutate layout placeholder 32pt -> 36pt without touching slides.
    const imported = await importPptx(built.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    assert.ok(imported.document instanceof DeckContainer);
    const importedMaster = imported.document.masters[0]!;
    const importedLayout = importedMaster.layouts[0]!;
    const oldPhs = importedLayout.props["placeholders"] as PlaceholderMap;
    const oldTitle = oldPhs["title"]!;
    const oldListStyles = oldTitle.listStyles ?? {};
    importedLayout.set({
      placeholders: {
        ...oldPhs,
        title: {
          ...oldTitle,
          listStyles: {
            ...oldListStyles,
            1: {
              ...oldListStyles[1],
              fontSize: "36pt",
            },
          },
        },
      },
    });

    const mutatedEmit = await emit(await resolve(imported.document));
    const mutatedZip = unzipSync(mutatedEmit.pptx);
    const mutatedSlide1 = strFromU8(mutatedZip["ppt/slides/slide1.xml"]!);
    const mutatedSlide2 = strFromU8(mutatedZip["ppt/slides/slide2.xml"]!);
    assert.doesNotMatch(mutatedSlide1.split("<p:sp>")[1] ?? "", /sz="3600"/u);
    assert.match(mutatedSlide1.split("<p:sp>")[2] ?? "", /sz="3200"/u);
    assert.match(mutatedSlide2, /sz="3200"/u);
    assert.match(mutatedSlide2, /val="CC0000"/u);

    // Verify Slide 1 title renders with 36pt in layout XML, Slide 2 retains 32pt, Slide 1 free stays 32pt.
    const mutatedLayoutXml = strFromU8(
      mutatedZip["ppt/slideLayouts/slideLayout1.xml"]!,
    );
    assert.match(mutatedLayoutXml, /sz="3600"/u);
    const mutatedValidated = await validatePptx(mutatedEmit.pptx);
    assert.deepEqual(mutatedValidated.errors, []);
    assert.equal(
      mutatedValidated.slides[0]?.objects[1]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      32,
    );
    assert.equal(
      mutatedValidated.slides[1]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      32,
    );

    // Clear ONLY fontSize on Slide 2 title while retaining #CC0000, and widen Slide 1 title only.
    const importedSlides = imported.document.children.filter(
      (child): child is SlideContainer =>
        child instanceof SlideContainer && child.kind === "slide",
    );
    const s1Title = importedSlides[0]!.placeholder("title") as TextNode;
    const s2Title = importedSlides[1]!.placeholder("title") as TextNode;
    s2Title.style({ fontSize: undefined });
    s1Title.style({ width: 560 });

    const clearedEmit = await emit(await resolve(imported.document));
    const clearedZip = unzipSync(clearedEmit.pptx);
    const clearedSlide1 = strFromU8(clearedZip["ppt/slides/slide1.xml"]!);
    const clearedSlide2 = strFromU8(clearedZip["ppt/slides/slide2.xml"]!);
    assert.match(clearedSlide1.split("<p:sp>")[1] ?? "", /<a:xfrm>/u);
    assert.match(
      clearedSlide1.split("<p:sp>")[1] ?? "",
      new RegExp(`cx="${560 * 9525}"`, "u"),
    );
    assert.match(clearedSlide2, /<p:spPr\/>/u);
    assert.doesNotMatch(clearedSlide2, /sz="/u);
    assert.match(clearedSlide2, /val="CC0000"/u);
  });

  it("isolates Slide.style and Deck.style from bound placeholders, cascades master txStyles, and emits differential Span overrides", async () => {
    const cascadeLayout = defineSlideLayout({
      id: "cascade",
      name: "Cascade",
      type: "tx",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: { color: "#0F172A" },
        },
        body: {
          type: "body",
          idx: 1,
          style: {
            position: "absolute",
            left: 64,
            top: 140,
            width: 832,
            height: 300,
          },
        },
      },
    });

    const built = await build(
      <Deck
        width={960}
        height={540}
        style={{ fontFamily: jostFont, fontSize: "14pt", color: "#22C55E" }}
      >
        <SlideMaster
          id="m-cascade"
          name="Cascade Master"
          placeholders={{
            title: {
              type: "title",
              style: {
                position: "absolute",
                left: 64,
                top: 40,
                width: 832,
                height: 64,
              },
            },
          }}
          textStyles={{
            titleStyle: {
              1: { fontFamily: jostFont, fontSize: "30pt", color: "#1D4ED8" },
            },
            bodyStyle: {
              1: { fontFamily: jostFont, fontSize: "20pt", color: "#334155" },
              2: {
                fontFamily: jostFont,
                fontSize: "16pt",
                color: "#64748B",
                list: { type: "bullet", character: "–" },
              },
            },
          }}
        >
          <SlideLayout layout={cascadeLayout} />
        </SlideMaster>
        <Slide
          id="s-cascade"
          layout={cascadeLayout}
          style={{ fontSize: "15pt", color: "#EF4444" }}
          placeholders={{
            title: "Master Geometry & TitleStyle",
            body: [
              <P key="l1">
                Level 1{" "}
                <Span style={{ fontWeight: "bold", color: "#0284C7" }}>
                  accent
                </Span>
              </P>,
              <P key="l2" style={{ list: { type: "bullet", level: 1 } }}>
                Level 2 inherited bullet
              </P>,
            ],
          }}
        >
          <Text
            id="free-child"
            style={{
              position: "absolute",
              left: 64,
              top: 460,
              width: 400,
              height: 36,
            }}
          >
            Free inherits Slide.style
          </Text>
        </Slide>
      </Deck>,
    );

    const validated = await validatePptx(built.pptx);
    assert.deepEqual(validated.errors, []);
    const s1 = validated.slides[0]!;
    assert.equal(s1.objects.length, 3);
    // Title inherited geometry from masterPlaceholder because layout omitted x/y/width/height.
    assert.deepEqual(s1.objects[0]?.boxEmu, {
      x: 64 * 9525,
      y: 40 * 9525,
      width: 832 * 9525,
      height: 64 * 9525,
    });
    // Free text absorbed Slide.style (15pt, #EF4444).
    assert.equal(s1.objects[2]?.text?.paragraphs[0]?.runs[0]?.fontSizePt, 15);
    assert.equal(s1.objects[2]?.text?.paragraphs[0]?.runs[0]?.color, "#EF4444");

    const zipEntries = unzipSync(built.pptx);
    const slideXml = strFromU8(zipEntries["ppt/slides/slide1.xml"]!);
    const bodyXml = slideXml.split("<p:sp>")[2] ?? "";
    // Body placeholder does NOT absorb Deck.style (14pt #22C55E) or Slide.style (15pt #EF4444).
    assert.doesNotMatch(bodyXml, /EF4444|22C55E/u);
    assert.doesNotMatch(bodyXml, /sz="1400"|sz="1500"/u);
    // Inline Span only emits its local bold + color overrides.
    assert.match(bodyXml, /b="1"/u);
    assert.match(bodyXml, /val="0284C7"/u);
    assert.doesNotMatch(bodyXml, /sz="2000"/u);
  });

  it("reports runtime diagnostics for nested placeholders, duplicates, unknown keys, missing layout, and incompatible role", async () => {
    const hasDiagnosticCode = (error: unknown, code: string): boolean =>
      error instanceof BuildError &&
      error.diagnostics.some((entry) => entry.code === code);

    await assert.rejects(
      () =>
        build(
          <Deck width={960} height={540}>
            <SlideMaster id="m-err">
              <SlideLayout layout={sectionLayout} />
            </SlideMaster>
            <Slide id="s-nested" layout={sectionLayout}>
              <Box style={{ width: 300, height: 100 }}>
                <Text placeholder="title">Nested</Text>
              </Box>
            </Slide>
          </Deck>,
        ),
      (error: unknown) => hasDiagnosticCode(error, "invalid-structure"),
    );

    await assert.rejects(
      () =>
        build(
          deck({ width: 960, height: 540 }).append(
            slideMaster({ id: "m-dup" }).append(slideLayout(sectionLayout)),
            slide({ id: "s-dup", layout: sectionLayout }).append(
              text("First", { placeholder: "title" }),
              text("Second", { placeholder: "title" }),
            ),
          ),
        ),
      (error: unknown) => hasDiagnosticCode(error, "duplicate-id"),
    );

    await assert.rejects(
      () =>
        build(
          deck({ width: 960, height: 540 }).append(
            slideMaster({ id: "m-unk" }).append(slideLayout(sectionLayout)),
            slide({ id: "s-unk", layout: sectionLayout }).append(
              text("Unknown", { placeholder: "missing" }),
            ),
          ),
        ),
      (error: unknown) => hasDiagnosticCode(error, "broken-reference"),
    );

    await assert.rejects(
      () =>
        build(
          deck({ width: 960, height: 540 }).append(
            slide({ id: "s-nolayout" }).append(
              text("Orphan", { placeholder: "title" }),
            ),
          ),
        ),
      (error: unknown) => hasDiagnosticCode(error, "invalid-structure"),
    );

    await assert.rejects(
      () =>
        build(
          deck({ width: 960, height: 540 }).append(
            slideMaster({ id: "m-incompat" }).append(
              slideLayout(heroPictureLayout),
            ),
            slide({ id: "s-incompat", layout: heroPictureLayout }).append(
              text("Wrong role", { placeholder: "hero" }),
            ),
          ),
        ),
      (error: unknown) => hasDiagnosticCode(error, "invalid-structure"),
    );

    await assert.rejects(
      () =>
        build(
          <Deck width={960} height={540}>
            <SlideMaster id="m-incompat-img">
              <SlideLayout layout={sectionLayout} />
            </SlideMaster>
            <Slide id="s-incompat-img" layout={sectionLayout}>
              <Image src={tinyPng} placeholder="title" />
            </Slide>
          </Deck>,
        ),
      (error: unknown) => hasDiagnosticCode(error, "invalid-structure"),
    );
  });

  it("rejects nativePlaceholder as an unknown author property on every placeholder-capable object", async () => {
    const objects = [
      text("Caption"),
      image({ src: tinyPng }),
      table({ columns: [100] }).append(row({}).append(cell("Value"))),
      chart({ groups: sampleChartGroups }),
      placeholder(),
    ];
    for (const object of objects) {
      object.set({ nativePlaceholder: { type: "obj", idx: 13 } } as never);
      await assert.rejects(
        build(
          deck({ width: 960, height: 540 }).append(
            slideMaster({ id: "master" }).append(
              slideLayout(contentMatrixLayout),
            ),
            slide({ id: "page", layout: contentMatrixLayout }).append(object),
          ),
        ),
        (error: unknown) => {
          assert.ok(error instanceof BuildError);
          assert.ok(
            error.diagnostics.some(
              (entry) =>
                entry.code === "unknown-prop" &&
                entry.prop === "nativePlaceholder",
            ),
            String(error),
          );
          return true;
        },
      );
    }
  });

  it("fills pic, tbl, chart, and generic content placeholders in TSX and vanilla", async () => {
    const jsxDoc = (
      <Deck width={960} height={540}>
        <SlideMaster id="m-content" name="Content Master" preserve>
          <SlideLayout layout={contentMatrixLayout} />
        </SlideMaster>
        <Slide
          id="s-content-1"
          layout={contentMatrixLayout}
          placeholders={{
            picSlot: <Image src={tinyPng} />,
            tableSlot: (
              <Table columns={["1fr", "1fr"]}>
                <Row style={{ height: 40 }}>
                  <Cell>Metric</Cell>
                  <Cell>Value</Cell>
                </Row>
                <Row style={{ height: 40 }}>
                  <Cell>ARR</Cell>
                  <Cell>$12M</Cell>
                </Row>
              </Table>
            ),
            chartSlot: <Chart groups={sampleChartGroups} />,
            genericSlot: <Image src={tinyPng} />,
          }}
        />
        <Slide
          id="s-content-2"
          layout={contentMatrixLayout}
          placeholders={{
            genericSlot: (
              <Table columns={["1fr", "1fr"]}>
                <Row style={{ height: 36 }}>
                  <Cell>Quarter</Cell>
                  <Cell>Growth</Cell>
                </Row>
              </Table>
            ),
          }}
        />
        <Slide
          id="s-content-3"
          layout={contentMatrixLayout}
          placeholders={{
            genericSlot: <Chart groups={sampleChartGroups} />,
          }}
        />
        <Slide
          id="s-content-4"
          layout={contentMatrixLayout}
          placeholders={{
            genericSlot: "Generic text on slide 4",
          }}
        />
      </Deck>
    );

    const vanillaDoc = deck({ width: 960, height: 540 }).append(
      slideMaster({
        id: "m-content",
        name: "Content Master",
        preserve: true,
      }).append(slideLayout(contentMatrixLayout)),
      slide({
        id: "s-content-1",
        layout: contentMatrixLayout,
        placeholders: {
          picSlot: image({ src: tinyPng }),
          tableSlot: table({ columns: ["1fr", "1fr"] }).append(
            row({ style: { height: 40 } }).append(
              cell("Metric"),
              cell("Value"),
            ),
            row({ style: { height: 40 } }).append(cell("ARR"), cell("$12M")),
          ),
          chartSlot: chart({ groups: sampleChartGroups }),
          genericSlot: image({ src: tinyPng }),
        },
      }),
      slide({
        id: "s-content-2",
        layout: contentMatrixLayout,
        placeholders: {
          genericSlot: table({ columns: ["1fr", "1fr"] }).append(
            row({ style: { height: 36 } }).append(
              cell("Quarter"),
              cell("Growth"),
            ),
          ),
        },
      }),
      slide({
        id: "s-content-3",
        layout: contentMatrixLayout,
        placeholders: {
          genericSlot: chart({ groups: sampleChartGroups }),
        },
      }),
      slide({
        id: "s-content-4",
        layout: contentMatrixLayout,
        placeholders: {
          genericSlot: "Generic text on slide 4",
        },
      }),
    );

    const jsxBuilt = await build(jsxDoc);
    const vanillaBuilt = await build(vanillaDoc);
    assert.deepEqual(jsxBuilt.report, vanillaBuilt.report);

    const validated = await validatePptx(vanillaBuilt.pptx);
    assert.deepEqual(validated.errors, []);
    assert.equal(validated.slides.length, 4);

    // Slide 1 fills the generic content slot with Image and inherits its bounds.
    const s1 = validated.slides[0]!;
    assert.equal(s1.objects.length, 4);
    assert.equal(s1.objects[0]?.kind, "image");
    assert.equal(s1.objects[0]?.placeholder?.type, "pic");
    assert.equal(s1.objects[0]?.placeholder?.idx, 10);
    assert.equal(s1.objects[0]?.hasLocalTransform, false);
    assert.deepEqual(s1.objects[0]?.boxEmu, {
      x: 40 * 9525,
      y: 40 * 9525,
      width: 200 * 9525,
      height: 140 * 9525,
    });
    assert.equal(s1.objects[1]?.kind, "table");
    assert.equal(s1.objects[1]?.placeholder?.type, "tbl");
    assert.equal(s1.objects[1]?.placeholder?.idx, 11);
    assert.equal(s1.objects[1]?.boxEmu.x, 260 * 9525);
    assert.equal(s1.objects[1]?.boxEmu.width, 300 * 9525);
    assert.equal(s1.objects[2]?.kind, "chart");
    assert.equal(s1.objects[2]?.placeholder?.type, "chart");
    assert.equal(s1.objects[2]?.placeholder?.idx, 12);
    assert.deepEqual(s1.objects[2]?.boxEmu, {
      x: 580 * 9525,
      y: 40 * 9525,
      width: 320 * 9525,
      height: 180 * 9525,
    });
    assert.equal(s1.objects[3]?.kind, "image");
    assert.equal(s1.objects[3]?.placeholder?.idx, 13);
    assert.equal(s1.objects[3]?.hasLocalTransform, false);

    // Slides 2, 3, 4 reuse the same content slot with Table, Chart, and Text.
    assert.equal(validated.slides[1]?.objects[0]?.kind, "table");
    assert.equal(validated.slides[1]?.objects[0]?.placeholder?.idx, 13);
    assert.equal(validated.slides[2]?.objects[0]?.kind, "chart");
    assert.equal(validated.slides[2]?.objects[0]?.placeholder?.idx, 13);
    assert.equal(validated.slides[3]?.objects[0]?.kind, "shape");
    assert.equal(validated.slides[3]?.objects[0]?.placeholder?.idx, 13);

    const zip = unzipSync(vanillaBuilt.pptx);
    const s1Xml = strFromU8(zip["ppt/slides/slide1.xml"]!);
    assert.match(
      s1Xml,
      /<p:pic>[\s\S]*?<p:ph type="pic" idx="10"\/>[\s\S]*?<p:spPr\/>/u,
    );
    assert.match(
      s1Xml,
      /<p:graphicFrame>[\s\S]*?<p:ph type="tbl" idx="11"\/>/u,
    );
    assert.match(
      s1Xml,
      /<p:graphicFrame>[\s\S]*?<p:ph type="chart" idx="12"\/>/u,
    );

    // Import and reuse the same imported layout's genericSlot across object types.
    const reimported = await importPptx(vanillaBuilt.pptx);
    assert.deepEqual(reimported.report.diagnostics, []);
    assert.ok(reimported.document instanceof DeckContainer);
    const importedLayout = reimported.document.masters[0]!.layouts[0]!;
    const importedPlaceholders = importedLayout.props[
      "placeholders"
    ] as PlaceholderMap;
    const reimportedGeneric = Object.values(importedPlaceholders).find(
      (spec) => spec.idx === 13,
    );
    assert.equal(reimportedGeneric?.type, "content");

    const reimportedPicKey = Object.entries(importedPlaceholders).find(
      ([, spec]) => spec.idx === 10,
    )?.[0];
    assert.ok(reimportedPicKey !== undefined);

    // Local override on pic placeholder emits <a:xfrm>.
    const importedS1 = reimported.document.children.filter(
      (child): child is SlideContainer =>
        child instanceof SlideContainer && child.kind === "slide",
    )[0]!;
    importedS1
      .placeholder(reimportedPicKey)
      ?.style({ position: "absolute", left: 55 });
    const overriddenEmit = await emit(await resolve(reimported.document));
    const overriddenValidated = await validatePptx(overriddenEmit.pptx);
    assert.deepEqual(overriddenValidated.errors, []);
    assert.equal(
      overriddenValidated.slides[0]?.objects[0]?.hasLocalTransform,
      true,
    );
    assert.equal(
      overriddenValidated.slides[0]?.objects[0]?.boxEmu.x,
      55 * 9525,
    );
  });

  it("rejects incompatible content types in pic, tbl, and chart placeholders at runtime", async () => {
    const jsxTextInPic = (
      <Deck>
        <SlideMaster id="m-err">
          <SlideLayout layout={contentMatrixLayout} />
        </SlideMaster>
        <Slide
          id="s-err-jsx"
          layout={contentMatrixLayout}
          placeholders={{
            // Cast mimics runtime bypass across JSX boundaries.
            picSlot: <Text>Wrong</Text>,
          }}
        />
      </Deck>
    );
    await assert.rejects(
      () => build(jsxTextInPic),
      (err: unknown) =>
        err instanceof BuildError &&
        err.diagnostics.some((d) => d.code === "invalid-structure"),
    );

    const tblInPic = deck().append(
      slideMaster({ id: "m-err2" }).append(slideLayout(contentMatrixLayout)),
      slide({
        id: "s-err-tbl",
        layout: contentMatrixLayout,
        placeholders: {
          picSlot: table({ columns: [100] }).append(
            row().append(cell("No")),
          ) as unknown as ReturnType<typeof image>,
        },
      }),
    );
    await assert.rejects(
      () => build(tblInPic),
      (err: unknown) =>
        err instanceof BuildError &&
        err.diagnostics.some((d) => d.code === "invalid-structure"),
    );

    const chartInTbl = deck().append(
      slideMaster({ id: "m-err3" }).append(slideLayout(contentMatrixLayout)),
      slide({
        id: "s-err-chart",
        layout: contentMatrixLayout,
        placeholders: {
          tableSlot: chart({
            groups: sampleChartGroups,
          }) as unknown as ReturnType<typeof table>,
        },
      }),
    );
    await assert.rejects(
      () => build(chartInTbl),
      (err: unknown) =>
        err instanceof BuildError &&
        err.diagnostics.some((d) => d.code === "invalid-structure"),
    );
  });

  it("roundtrips content and obj slots as distinct OOXML placeholder types", async () => {
    const layout = defineSlideLayout({
      id: "content-roles",
      name: "Content Roles",
      placeholders: {
        content: { type: "content" },
        object: { type: "obj", idx: 1 },
        diagram: { type: "dgm", idx: 2 },
        media: { type: "media", idx: 3 },
      },
    });
    const checkBlankSlotTypes = () => {
      void (
        <Slide
          id="blank-diagram-and-media"
          layout={layout}
          placeholders={{ diagram: placeholder(), media: placeholder() }}
        />
      );
      void (
        <Slide
          id="populated-diagram"
          layout={layout}
          // @ts-expect-error -- the branded Image result cannot fill a diagram slot
          placeholders={{ diagram: Image({ src: tinyPng }) }}
        />
      );
      slide({
        id: "populated-media",
        layout,
        // @ts-expect-error -- media slots only accept unpopulated Placeholder nodes
        placeholders: { media: text("Unsupported media replacement") },
      });
    };
    void checkBlankSlotTypes;

    await assert.rejects(
      build(
        <Deck>
          <SlideMaster>
            <SlideLayout layout={layout} />
          </SlideMaster>
          <Slide id="invalid-diagram" layout={layout}>
            <Image placeholder="diagram" src={tinyPng} />
          </Slide>
        </Deck>,
      ),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (item) =>
            item.code === "invalid-structure" &&
            item.path === "deck/slide[invalid-diagram]/image[1]",
        ),
    );

    const built = await build(
      deck({ width: 640, height: 360 }).append(
        slideMaster({
          id: "content-master",
          name: "Content Master",
          placeholders: {
            body: {
              type: "body",
              style: {
                position: "absolute",
                left: 48,
                top: 64,
                width: 240,
                height: 120,
              },
            },
          },
        }).append(slideLayout(layout)),
        slide({
          id: "s-content",
          layout,
          placeholders: { diagram: placeholder(), media: placeholder() },
        }).append(
          placeholder({ placeholder: "content" }),
          placeholder({ placeholder: "object" }),
        ),
      ),
    );
    const zip = unzipSync(built.pptx);
    for (const part of [
      "ppt/slideLayouts/slideLayout1.xml",
      "ppt/slides/slide1.xml",
    ]) {
      const xml = strFromU8(zip[part]!);
      assert.match(xml, /<p:ph\/>/u);
      assert.match(xml, /<p:ph type="obj" idx="1"\/>/u);
    }

    const imported = await importPptx(built.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    assert.ok(imported.document instanceof DeckContainer);
    const importedLayout = imported.document.masters[0]?.layouts[0];
    const importedSpecs = importedLayout?.props[
      "placeholders"
    ] as PlaceholderMap;
    assert.deepEqual(
      Object.values(importedSpecs).map(({ type }) => type),
      ["content", "obj", "dgm", "media"],
    );
    const importedSlide = imported.document.children.find(
      (child): child is SlideContainer => child instanceof SlideContainer,
    );
    for (const key of Object.keys(importedSpecs)) {
      assert.equal(importedSlide?.placeholder(key)?.kind, "placeholder");
    }
  });

  it("assigns distinct placeholder idx values when multiple layout placeholders omit idx so PowerPoint does not collide at implicit idx=0", async () => {
    const unindexedLayout = defineSlideLayout({
      id: "unindexed-content",
      name: "Unindexed Content",
      type: "obj",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 48,
            top: 64,
            width: 544,
            height: 56,
            fontFamily: jostFont,
            fontSize: "32pt",
            color: "#0F172A",
          },
        },
        body: {
          type: "body",
          style: {
            position: "absolute",
            left: 48,
            top: 136,
            width: 544,
            height: 140,
            fontFamily: jostFont,
            fontSize: "14pt",
            color: "#334155",
          },
        },
      },
    });

    const built = await build(
      deck({ width: 640, height: 360 }).append(
        slideMaster({ id: "m-idx", name: "Master Idx" }).append(
          slideLayout(unindexedLayout),
        ),
        slide({
          id: "s-idx",
          layout: unindexedLayout,
          placeholders: {
            title: "Main Title",
            body: "Main Body",
          },
        }),
      ),
      { embedFonts: "subset" },
    );

    const validated = await validatePptx(built.pptx);
    assert.deepEqual(validated.errors, []);

    const zip = unzipSync(built.pptx);
    const layoutXml = strFromU8(zip["ppt/slideLayouts/slideLayout1.xml"]!);
    const slideXml = strFromU8(zip["ppt/slides/slide1.xml"]!);
    assert.match(layoutXml, /<p:ph type="title"\/>/u);
    assert.match(layoutXml, /<p:ph type="body" idx="1"\/>/u);
    assert.match(slideXml, /<p:ph type="title"\/>/u);
    assert.match(slideXml, /<p:ph type="body" idx="1"\/>/u);

    const imported = await importPptx(built.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    const importedSlides = imported.document.children.filter(
      (child): child is SlideContainer =>
        child instanceof SlideContainer && child.kind === "slide",
    );
    assert.ok(importedSlides[0]?.placeholder("title") !== undefined);
    assert.ok(importedSlides[0]?.placeholder("body") !== undefined);
  });

  it("emits and roundtrips full master/layout placeholder visuals while keeping bound slide spPr strictly differential", async () => {
    const idleVisualLayout = defineSlideLayout({
      id: "idle-visual",
      name: "Idle Visual",
      type: "cust",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 64,
            top: 48,
            width: 400,
            height: 80,
            fontFamily: jostFont,
            fontSize: "24pt",
            color: "#FFFFFF",
            background: "#DC2626",
            border: { color: "#1E293B", width: 2 },
            borderRadius: 12,
            rotate: 8,
          },
        },
        badge: {
          type: "body",
          idx: 1,
          style: {
            position: "absolute",
            left: 520,
            top: 48,
            width: 120,
            height: 80,
            background: { image: tinyPng },
          },
        },
      },
    });

    const usedVisualLayout = defineSlideLayout({
      id: "used-visual",
      name: "Used Visual",
      type: "title",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 64,
            top: 48,
            width: 400,
            height: 80,
            fontFamily: jostFont,
            fontSize: "24pt",
            color: "#FFFFFF",
            background: "#DC2626",
            border: { color: "#1E293B", width: 2 },
            rotate: 8,
          },
        },
      },
    });

    const built = await build(
      <Deck width={960} height={540}>
        <SlideMaster id="visual-master" name="Visual Master" preserve>
          <SlideLayout layout={idleVisualLayout} />
          <SlideLayout layout={usedVisualLayout} />
        </SlideMaster>
        <Slide
          id="slide-inherited"
          layout={usedVisualLayout}
          placeholders={{ title: "Inherited Card" }}
        />
        <Slide
          id="slide-local-bg"
          layout={usedVisualLayout}
          placeholders={{
            title: <Text style={{ background: "#2563EB" }}>Local Fill</Text>,
          }}
        />
      </Deck>,
      { embedFonts: "full" },
    );

    const validated = await validatePptx(built.pptx);
    assert.deepEqual(validated.errors, []);

    const zip = unzipSync(built.pptx);
    const idleLayoutXml = strFromU8(zip["ppt/slideLayouts/slideLayout1.xml"]!);
    const idleLayoutRels = strFromU8(
      zip["ppt/slideLayouts/_rels/slideLayout1.xml.rels"]!,
    );
    const usedLayoutXml = strFromU8(zip["ppt/slideLayouts/slideLayout2.xml"]!);
    const slide1Xml = strFromU8(zip["ppt/slides/slide1.xml"]!);
    const slide2Xml = strFromU8(zip["ppt/slides/slide2.xml"]!);

    // Idle layout placeholder carries full declared visuals, border, roundRect, rotation, and image relationship.
    assert.match(idleLayoutXml, /val="DC2626"/u);
    assert.match(idleLayoutXml, /<a:ln w="19050">/u);
    assert.match(idleLayoutXml, /val="1E293B"/u);
    assert.match(idleLayoutXml, /prst="roundRect"/u);
    assert.match(idleLayoutXml, /rot="480000"/u);
    assert.match(idleLayoutXml, /<a:blipFill/u);
    assert.match(idleLayoutRels, /relationships\/image/u);

    // Used layout also emits its placeholder visuals natively.
    assert.match(usedLayoutXml, /val="DC2626"/u);

    // Slide 1 does NOT materialize inherited background/border/rotation onto slide <p:spPr>.
    assert.match(slide1Xml, /<p:spPr\/>/u);
    assert.doesNotMatch(slide1Xml, /DC2626/u);
    assert.doesNotMatch(slide1Xml, /1E293B/u);
    assert.doesNotMatch(slide1Xml, /rot="480000"/u);

    // Slide 2 only emits its local backgroundColor override (#2563EB) without materializing inherited border/rotation.
    assert.match(slide2Xml, /val="2563EB"/u);
    assert.doesNotMatch(slide2Xml, /1E293B/u);
    assert.doesNotMatch(slide2Xml, /rot="480000"/u);

    // Static preview still paints the inherited #DC2626 card on Slide 1.
    const painted = await preview(
      <Deck width={960} height={540}>
        <SlideMaster id="visual-master" name="Visual Master" preserve>
          <SlideLayout layout={usedVisualLayout} />
        </SlideMaster>
        <Slide
          id="slide-inherited"
          layout={usedVisualLayout}
          placeholders={{ title: "Inherited Card" }}
        />
      </Deck>,
    );
    assert.match(painted.pages[0]?.svg ?? "", /#DC2626/u);

    // Roundtrip import preserves idle layout placeholder visuals + image fill and keeps slide1 <p:spPr/> differential.
    const imported = await importPptx(built.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    assert.ok(imported.document instanceof DeckContainer);
    const importedIdlePhs = imported.document.masters[0]!.layouts[0]!.props[
      "placeholders"
    ] as PlaceholderMap;
    assert.equal(importedIdlePhs["title"]?.style?.background, "#DC2626");
    const titleBorder = importedIdlePhs["title"]?.style?.border;
    assert.ok(typeof titleBorder === "object" && titleBorder !== null);
    assert.deepEqual(
      { ...titleBorder },
      {
        color: "#1E293B",
        width: 2,
      },
    );
    assert.equal(importedIdlePhs["title"]?.style?.rotate, 8);
    assert.ok(
      Math.abs((importedIdlePhs["title"]?.style?.borderRadius ?? 0) - 12) <
        0.05,
    );
    assert.ok(importedIdlePhs["body"]?.style?.background !== undefined);

    const rebuilt = await build(imported.document, { embedFonts: "full" });
    const rebuiltZip = unzipSync(rebuilt.pptx);
    assert.match(
      strFromU8(rebuiltZip["ppt/slideLayouts/slideLayout1.xml"]!),
      /val="DC2626"/u,
    );
    assert.match(
      strFromU8(rebuiltZip["ppt/slides/slide1.xml"]!),
      /<p:spPr\/>/u,
    );
    assert.doesNotMatch(
      strFromU8(rebuiltZip["ppt/slides/slide1.xml"]!),
      /DC2626/u,
    );
  });

  it("rejects invalid LayoutPlaceholderSpec.geometry values at runtime via geometrySchema", () => {
    assert.throws(() =>
      defineSlideLayout({
        id: "l",
        placeholders: {
          t: { type: "title", geometry: 123 as never },
        },
      }),
    );
  });

  it("does not leak inherited layout rotate or flipH when slide placeholder overrides only box dimensions", async () => {
    const layout = defineSlideLayout({
      id: "rot-flip-layout",
      name: "Rotated Flipped Layout",
      type: "titleOnly",
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 64,
            top: 48,
            width: 360,
            height: 80,
            fontFamily: jostFont,
            flipH: true,
            rotate: 8,
          },
        },
      },
    });

    const built = await build(
      <Deck width={960} height={540}>
        <SlideMaster id="m-rot">
          <SlideLayout layout={layout} />
        </SlideMaster>
        <Slide id="s1" layout={layout}>
          <Text placeholder="title" style={{ width: 500 }}>
            Hi
          </Text>
        </Slide>
      </Deck>,
      { embedFonts: "full" },
    );
    const validated = await validatePptx(built.pptx);
    assert.deepEqual(validated.errors, []);

    const zip = unzipSync(built.pptx);
    const slide1Xml = strFromU8(zip["ppt/slides/slide1.xml"]!);
    assert.match(slide1Xml, /<a:xfrm>/u);
    assert.doesNotMatch(slide1Xml, /rot=/u);
    assert.doesNotMatch(slide1Xml, /flipH=/u);

    const imported = await importPptx(built.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    assert.ok(imported.document instanceof DeckContainer);
    const importedLayout = imported.document.masters[0]!.layouts[0]!;
    const importedPhs = importedLayout.props["placeholders"] as PlaceholderMap;
    assert.equal(importedPhs["title"]?.style?.flipH, true);
    assert.equal(importedPhs["title"]?.style?.rotate, 8);

    const importedSlide = imported.document.children.find(
      (c): c is SlideContainer =>
        c instanceof SlideContainer && c.kind === "slide",
    )!;
    const importedText = importedSlide.children.find(
      (c): c is TextNode => c instanceof CommonNode && c.kind === "text",
    )!;
    assert.equal(
      (importedText.props["style"] as Record<string, unknown> | undefined)
        ?.rotate,
      undefined,
    );

    importedLayout.set({
      placeholders: {
        ...importedPhs,
        title: {
          ...importedPhs["title"],
          style: { ...importedPhs["title"]?.style, rotate: 15 },
        },
      },
    });
    const rebuilt = await build(imported.document, { embedFonts: "full" });
    const rebuiltValidated = await validatePptx(rebuilt.pptx);
    assert.deepEqual(rebuiltValidated.errors, []);
    const rebuiltZip = unzipSync(rebuilt.pptx);
    assert.match(
      strFromU8(rebuiltZip["ppt/slideLayouts/slideLayout1.xml"]!),
      /rot="900000"/u,
    );
    assert.doesNotMatch(
      strFromU8(rebuiltZip["ppt/slides/slide1.xml"]!),
      /rot=/u,
    );
    assert.equal(
      rebuiltValidated.slides[0]?.objects[0]?.rotationDegrees,
      undefined,
    );
    const rebuiltPreview = await preview(imported.document);
    assert.match(rebuiltPreview.pages[0]?.svg ?? "", /rotate\(15\)/u);
    assert.match(rebuiltPreview.pages[0]?.svg ?? "", /scale\(-1 1\)/u);
  });

  it("preserves slide-local borderRadius override without local box across emit and importPptx", async () => {
    const layout = defineSlideLayout({
      id: "radius-layout",
      name: "Radius Layout",
      type: "titleOnly",
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 64,
            top: 48,
            width: 400,
            height: 80,
          },
        },
      },
    });

    const built = await build(
      <Deck width={960} height={540}>
        <SlideMaster id="m-rad">
          <SlideLayout layout={layout} />
        </SlideMaster>
        <Slide id="s1" layout={layout}>
          <Text placeholder="title" style={{ borderRadius: 16 }}>
            Hi
          </Text>
        </Slide>
      </Deck>,
    );
    const validated = await validatePptx(built.pptx);
    assert.deepEqual(validated.errors, []);

    const zip = unzipSync(built.pptx);
    const slide1Xml = strFromU8(zip["ppt/slides/slide1.xml"]!);
    assert.doesNotMatch(slide1Xml, /<p:spPr>[\s\S]*?<a:xfrm/u);
    assert.match(slide1Xml, /<a:prstGeom prst="roundRect">/u);

    const imported = await importPptx(built.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    assert.ok(imported.document instanceof DeckContainer);
    const importedSlide = imported.document.children.find(
      (c): c is SlideContainer =>
        c instanceof SlideContainer && c.kind === "slide",
    )!;
    const importedText = importedSlide.children.find(
      (c): c is TextNode => c instanceof CommonNode && c.kind === "text",
    )!;
    assert.equal(importedText.props["x"], undefined);
    assert.equal(importedText.props["y"], undefined);
    assert.equal(importedText.props["width"], undefined);
    assert.equal(importedText.props["height"], undefined);
    const style = importedText.props["style"] as
      | Record<string, unknown>
      | undefined;
    assert.ok(Math.abs(((style?.borderRadius as number) ?? 0) - 16) < 0.05);
  });

  it("adopts imperative CommonNode values in Slide placeholders matching imperative slide()", async () => {
    const richLayout = defineSlideLayout({
      id: "rich-ph",
      name: "Rich Placeholders",
      type: "obj",
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 40,
            top: 24,
            width: 880,
            height: 48,
            fontFamily: jostFont,
            fontSize: "24pt",
          },
        },
        lead: {
          type: "body",
          idx: 1,
          style: {
            position: "absolute",
            left: 40,
            top: 84,
            width: 420,
            height: 80,
            fontFamily: jostFont,
            fontSize: "14pt",
          },
        },
        mixed: {
          type: "body",
          idx: 2,
          style: {
            position: "absolute",
            left: 40,
            top: 176,
            width: 420,
            height: 80,
            fontFamily: jostFont,
            fontSize: "14pt",
          },
        },
        pic: {
          type: "pic",
          idx: 3,
          style: {
            position: "absolute",
            left: 40,
            top: 270,
            width: 120,
            height: 90,
          },
        },
        tbl: {
          type: "tbl",
          idx: 4,
          style: {
            position: "absolute",
            left: 180,
            top: 270,
            width: 280,
            height: 120,
          },
        },
        chart: {
          type: "chart",
          idx: 5,
          style: {
            position: "absolute",
            left: 480,
            top: 84,
            width: 440,
            height: 300,
          },
        },
        num: {
          type: "sldNum",
          idx: 6,
          style: {
            position: "absolute",
            left: 840,
            top: 490,
            width: 80,
            height: 28,
            fontFamily: jostFont,
            fontSize: "12pt",
          },
        },
      },
    });

    const createNodes = () => ({
      titleNode: text("Imperative Title"),
      paraNode: paragraph("Imperative Paragraph"),
      spanNode: span("Inline Span"),
      picNode: image({ src: tinyPng }),
      tblNode: table({ columns: [140, 140] }).append(
        row({ style: { height: 32 } }).append(cell("Metric"), cell("Score")),
      ),
      chartNode: chart({
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
            series: [{ name: "Actual", values: [12, 18] }],
          },
        ],
      }),
      numNode: slideNumber(),
    });

    const jsxNodes = createNodes();
    const impNodes = createNodes();

    const jsxBuilt = await build(
      <Deck width={960} height={540}>
        <SlideMaster id="m1">
          <SlideLayout layout={richLayout} />
        </SlideMaster>
        <Slide
          id="s1"
          layout={richLayout}
          placeholders={{
            title: jsxNodes.titleNode,
            lead: jsxNodes.paraNode,
            mixed: [
              jsxNodes.spanNode,
              <Span key="tail"> + JSX Span</Span>,
              " + Text",
            ],
            pic: jsxNodes.picNode,
            tbl: jsxNodes.tblNode,
            chart: jsxNodes.chartNode,
            num: jsxNodes.numNode,
          }}
        />
      </Deck>,
    );

    const impBuilt = await build(
      deck({ width: 960, height: 540 }).append(
        slideMaster({ id: "m1" }).append(slideLayout(richLayout)),
        slide({
          id: "s1",
          layout: richLayout,
          placeholders: {
            title: impNodes.titleNode,
            lead: impNodes.paraNode,
            mixed: [impNodes.spanNode, span(" + JSX Span"), " + Text"],
            pic: impNodes.picNode,
            tbl: impNodes.tblNode,
            chart: impNodes.chartNode,
            num: impNodes.numNode,
          },
        }),
      ),
    );

    const jsxValidated = await validatePptx(jsxBuilt.pptx);
    const impValidated = await validatePptx(impBuilt.pptx);
    assert.deepEqual(jsxValidated.errors, []);
    assert.deepEqual(impValidated.errors, []);

    assert.deepEqual(
      jsxBuilt.report.slides[0]?.objects.map(
        ({ kind, text: value, box: b }) => ({
          kind,
          text: value,
          box: b,
        }),
      ),
      impBuilt.report.slides[0]?.objects.map(
        ({ kind, text: value, box: b }) => ({
          kind,
          text: value,
          box: b,
        }),
      ),
    );
    assert.deepEqual(
      jsxValidated.slides[0]?.objects.map(({ kind, placeholder }) => ({
        kind,
        placeholder,
      })),
      impValidated.slides[0]?.objects.map(({ kind, placeholder }) => ({
        kind,
        placeholder,
      })),
    );

    // Also verifies SpanNode directly as a text placeholder value.
    const spanOnlyBuilt = await build(
      <Deck width={960} height={540}>
        <SlideMaster id="m-span">
          <SlideLayout layout={richLayout} />
        </SlideMaster>
        <Slide
          id="s-span"
          layout={richLayout}
          placeholders={{ title: span("Span Only Title") }}
        />
      </Deck>,
    );
    assert.equal(
      spanOnlyBuilt.report.slides[0]?.objects[0]?.text,
      "Span Only Title",
    );

    // Rejects already-attached object nodes without mutating their placeholder prop.
    const externalHolder = box();
    const attachedChart = chart({
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A"] },
          series: [{ name: "S", values: [1] }],
        },
      ],
    });
    externalHolder.append(attachedChart);
    await assert.rejects(
      build(
        <Deck width={960} height={540}>
          <SlideMaster id="m-err">
            <SlideLayout layout={richLayout} />
          </SlideMaster>
          <Slide
            id="s-err"
            layout={richLayout}
            placeholders={{ chart: attachedChart }}
          />
        </Deck>,
      ),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "invalid-structure");
        return true;
      },
    );
    assert.equal(attachedChart.props["placeholder"], undefined);
    assert.equal(attachedChart.parent, externalHolder);
  });

  it("updates placeholder binding when a stateful re-render moves an adopted CommonNode from slotA to slotB", async () => {
    const dualSlotLayout = defineSlideLayout({
      id: "dual-slot",
      name: "Dual Slot",
      type: "twoTxTwoObj",
      placeholders: {
        slotA: {
          type: "body",
          idx: 1,
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 360,
            height: 120,
            fontFamily: jostFont,
            fontSize: 18,
          },
        },
        slotB: {
          type: "body",
          idx: 2,
          style: {
            position: "absolute",
            left: 480,
            top: 200,
            width: 360,
            height: 120,
            fontFamily: jostFont,
            fontSize: 18,
          },
        },
      },
    });

    const adopted = text("Moved Placeholder Text", { id: "moved-node" });
    const gate = Promise.withResolvers<void>();

    function MovingPlaceholderSlide() {
      const [slotKey, setSlotKey] = useState<"slotA" | "slotB">("slotA");
      useEffect(() => {
        if (slotKey === "slotA") {
          setSlotKey("slotB");
        } else {
          gate.resolve();
        }
      }, [slotKey]);

      return (
        <Slide
          id="s-move"
          layout={dualSlotLayout}
          placeholders={
            slotKey === "slotA" ? { slotA: adopted } : { slotB: adopted }
          }
        />
      );
    }

    const docPromise = expandDocument(
      <Deck width={960} height={540}>
        <SlideMaster id="m-move">
          <SlideLayout layout={dualSlotLayout} />
        </SlideMaster>
        <MovingPlaceholderSlide />
      </Deck>,
    );
    await gate.promise;
    const doc = await docPromise;

    assert.equal(adopted.props["placeholder"], "slotB");
    const slideNode = doc.query.get("s-move").node;
    assert.ok(slideNode instanceof SlideContainer);
    assert.deepEqual([...slideNode.children], [adopted]);

    const built = await build(doc);
    const validated = await validatePptx(built.pptx);
    assert.deepEqual(validated.errors, []);
    assert.equal(validated.slides[0]?.objects.length, 1);
    assert.equal(validated.slides[0]?.objects[0]?.placeholder?.idx, 2);
    assert.equal(built.report.slides[0]?.objects[0]?.box?.x, 480);
    assert.equal(built.report.slides[0]?.objects[0]?.box?.y, 200);
  });

  it("leaves adopted node.props.placeholder untouched on cross-deck ownership conflict, multi-slide contention, and Suspense AbortSignal cancellation", async () => {
    // 1. Detached node owned by another Deck (parent === undefined, foreign owner).
    const foreignNode = text("Foreign node", { id: "foreign" });
    const foreignSlide = slide({ id: "foreign-slide" }).append(foreignNode);
    deck({ width: 960, height: 540 }).append(foreignSlide);
    foreignNode.remove();
    assert.equal(foreignNode.parent, undefined);
    assert.equal(foreignNode.props["placeholder"], undefined);

    await assert.rejects(
      expandDocument(
        <Deck width={960} height={540}>
          <SlideMaster id="m-foreign">
            <SlideLayout layout={sectionLayout} />
          </SlideMaster>
          <Slide
            id="s-foreign"
            layout={sectionLayout}
            placeholders={{ title: foreignNode }}
          />
        </Deck>,
      ),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "invalid-structure");
        return true;
      },
    );
    assert.equal(foreignNode.props["placeholder"], undefined);
    assert.equal(foreignNode.parent, undefined);

    // 2. Contending across two <Slide>s in the same <Deck>.
    const contendedNode = text("Contended node", { id: "contended" });
    await assert.rejects(
      expandDocument(
        <Deck width={960} height={540}>
          <SlideMaster id="m-contend">
            <SlideLayout layout={sectionLayout} />
          </SlideMaster>
          <Slide
            id="s-contend-1"
            layout={sectionLayout}
            placeholders={{ title: contendedNode }}
          />
          <Slide
            id="s-contend-2"
            layout={sectionLayout}
            placeholders={{ body: contendedNode }}
          />
        </Deck>,
      ),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "invalid-structure");
        return true;
      },
    );
    assert.equal(contendedNode.props["placeholder"], undefined);
    assert.equal(contendedNode.parent, undefined);

    // 3. Aborting via AbortSignal during <Suspense> before commit.
    const suspendedNode = text("Suspended node", { id: "suspended" });
    const neverResolves = new Promise<string>(() => {});
    const renderStarted = Promise.withResolvers<void>();
    function PendingLabel() {
      renderStarted.resolve();
      const label = use(neverResolves);
      return <Text>{label}</Text>;
    }
    const controller = new AbortController();
    const cancelReason = new Error("aborted before commit");
    const pendingExpand = expandDocument(
      <Deck width={960} height={540}>
        <SlideMaster id="m-abort">
          <SlideLayout layout={sectionLayout} />
        </SlideMaster>
        <Suspense fallback={null}>
          <Slide
            id="s-abort"
            layout={sectionLayout}
            placeholders={{ title: suspendedNode }}
          >
            <PendingLabel />
          </Slide>
        </Suspense>
      </Deck>,
      { signal: controller.signal },
    );
    await renderStarted.promise;
    await Promise.resolve();
    controller.abort(cancelReason);
    await assert.rejects(
      pendingExpand,
      (error: unknown) => error === cancelReason,
    );
    assert.equal(suspendedNode.props["placeholder"], undefined);
    assert.equal(suspendedNode.parent, undefined);
  });
});
