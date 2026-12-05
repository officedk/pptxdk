import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { paintPng } from "@officedk/pptxdk/node";
import { documentCapabilities } from "@pptxdk/core";
import {
  deck,
  defineSlideLayout,
  font,
  shape,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@pptxdk/core/document";
import {
  CommonNode,
  DeckContainer,
  SlideContainer,
  SlideLayoutContainer,
  defineTheme,
  type LayoutPlaceholderSpec,
  type Theme,
} from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { createImporter } from "@pptxdk/core/stages";
import { decodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";
import { describe, expect, it } from "vitest";

import {
  runCapabilityScenario,
  type CapabilityScenario,
} from "../../../acceptance-runner.ts";
import { Text } from "../../../adapters.ts";
import { paint } from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import { footerPlaceholderScenario } from "./footer-mechanisms.ts";
import { masterLayoutOwnershipScenario } from "./master-layout-mechanisms.ts";
import { masterSharedCanvasScenario } from "./shared-canvas-mechanisms.ts";
import { nativeThemesRoundtripScenario } from "./theme-mechanisms.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const notoScFont = font("Noto Sans CJK SC", [
  {
    weight: 400,
    data: readFileSync(
      new URL(
        "../../../../assets/fonts/NotoSansSC-Regular.woff2",
        import.meta.url,
      ),
    ),
  },
]);

const jostFullFamilyFont = font(
  "Jost*",
  [
    {
      weight: 400,
      data: readFileSync(
        new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
    {
      weight: 400,
      style: "italic",
      data: readFileSync(
        new URL(
          "../../../../assets/fonts/Jost-400-Italic.ttf",
          import.meta.url,
        ),
      ),
    },
    {
      weight: 700,
      data: readFileSync(
        new URL("../../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
      ),
    },
    {
      weight: 700,
      style: "italic",
      data: readFileSync(
        new URL(
          "../../../../assets/fonts/Jost-700-BoldItalic.ttf",
          import.meta.url,
        ),
      ),
    },
  ],
  { substitute: true },
);

const importDocument = createImporter(documentCapabilities);
const resolveDocument = createResolver(documentCapabilities);

function readPngPixelHex(
  pngBytes: Uint8Array | undefined,
  x: number,
  y: number,
): string {
  assert.ok(pngBytes instanceof Uint8Array);
  const decoded = decodePng(pngBytes);
  const offset = (y * decoded.width + x) * 4;
  const r = decoded.data[offset] ?? 0;
  const g = decoded.data[offset + 1] ?? 0;
  const b = decoded.data[offset + 2] ?? 0;
  return `#${[r, g, b]
    .map((c) => c.toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase()}`;
}

function collectSlides(root: CommonNode): readonly SlideContainer[] {
  return root.children.filter(
    (child): child is SlideContainer =>
      child instanceof SlideContainer && child.kind === "slide",
  );
}

const inheritanceTitleLayout = defineSlideLayout({
  id: "inheritance-title-layout",
  name: "Inheritance Title Layout",
  type: "title",
  preserve: true,
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 48,
        top: 36,
        width: 544,
        height: 64,
        fontFamily: jostFont,
        fontSize: "32pt",
        color: "#0F172A",
      },
    },
  },
});

const layoutInheritanceOverrideScenario: CapabilityScenario = {
  id: "masters-layout-inheritance-vs-equal-override",
  capability: "masters",
  description:
    "Dual-author scenario contrasting a slide title inheriting layout 32pt fontSize with a sibling slide explicitly declaring an equal 32pt override.",
  visualCheckpoints: [
    "Page 1 renders layout-inherited 32pt title; Page 2 renders locally overridden equal-value 32pt crimson title.",
  ],
  nativeCheckpoints: [
    "slide1 omits local sz while slide2 emits sz='3200'; independent layout edit (32pt -> 20pt) updates slide1 while preserving slide2 at 32pt.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "m-inherit", name: "Inheritance Master", preserve: true },
        createElement(SlideLayout, { layout: inheritanceTitleLayout }),
      ),
      createElement(Slide, {
        id: "ph-inherited",
        layout: inheritanceTitleLayout,
        placeholders: { title: "Inherited 32pt" },
      }),
      createElement(Slide, {
        id: "ph-explicit-equal",
        layout: inheritanceTitleLayout,
        placeholders: {
          title: createElement(
            Text,
            { style: { fontSize: "32pt", color: "#CC0000" } },
            "Explicit Equal 32pt",
          ),
        },
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "m-inherit",
        name: "Inheritance Master",
        preserve: true,
      }).append(slideLayout(inheritanceTitleLayout)),
      slide({
        id: "ph-inherited",
        layout: inheritanceTitleLayout,
        placeholders: { title: "Inherited 32pt" },
      }),
      slide({
        id: "ph-explicit-equal",
        layout: inheritanceTitleLayout,
        placeholders: {
          title: text("Explicit Equal 32pt", {
            style: { fontSize: "32pt", color: "#CC0000" },
          }),
        },
      }),
    );
  },
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 2);
    // Slide 1 omits local sz and inherits 32pt from layout; Slide 2 explicitly declares equal-value 32pt.
    assert.equal(
      validation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      undefined,
    );
    assert.equal(
      validation.slides[1]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      32,
    );
    assert.deepEqual(preview.pages[0]?.errors, []);
    assert.deepEqual(preview.pages[1]?.errors, []);
  },
};

describe("Masters capability acceptance, external fixtures, inheritance & isolation", () => {
  it("runs masters dual-author mechanism scenarios through shared runner with single pure-file roundtrip", async () => {
    for (const scenario of [
      masterLayoutOwnershipScenario,
      masterSharedCanvasScenario,
      footerPlaceholderScenario,
      nativeThemesRoundtripScenario,
    ]) {
      const execution = await runCapabilityScenario(scenario);
      assert.equal(execution.runs.length, 2);
      assert.deepEqual(
        execution.runs.map((run) => run.author),
        ["jsx", "document"],
      );
      assert.deepEqual(execution.roundtrip.importReport.diagnostics, []);
    }
  });

  it("isolates pure-file recovery from extra-font-environment observation and verifies embedded-font recovery", async () => {
    // 1. Unembedded theme fonts: pure-file roundtrip preserves native theme/clrMap/themeOverride without font reattachment,
    //    while static paint requires an explicit extra font environment supplied on an independent editable instance.
    const themeExec = await runCapabilityScenario(
      nativeThemesRoundtripScenario,
    );
    for (const page of themeExec.roundtrip.preview.pages) {
      assert.equal(
        page.svg,
        undefined,
        `Pure-file roundtrip page ${page.page} without embedded font must omit svg`,
      );
      assert.ok(
        page.errors.some((err) => err.code === "preview-missing-font"),
        `Pure-file roundtrip page ${page.page} must report preview-missing-font`,
      );
    }

    // Extra font environment observation on an independent editable instance (never mutating themeExec.roundtrip).
    const editableTheme = await themeExec.openEditableRoundtripDocument();
    assert.ok(editableTheme.document instanceof DeckContainer);
    for (const master of editableTheme.document.masters) {
      const existingTheme = master.theme as Theme | undefined;
      if (existingTheme !== undefined) {
        master.set({
          theme: {
            ...existingTheme,
            fonts: { major: jostFont, minor: jostFont },
          },
        });
      }
    }
    const extraFontResolution = await resolveDocument(editableTheme.document);
    const extraFontSvg = await paint(extraFontResolution);
    const extraFontPaint = await paintPng(extraFontResolution);
    assert.equal(
      extraFontSvg.pages.length,
      3,
      "Extra font environment observation (explicit Jost* TTF attached on editable instance): expected 3 pages",
    );
    for (const [i, page] of extraFontPaint.pages.entries()) {
      assert.deepEqual(extraFontSvg.pages[i]?.errors, []);
      assert.deepEqual(
        page.errors,
        [],
        `Extra font environment observation page ${page.page} expected zero errors`,
      );
      assert.ok(page.png instanceof Uint8Array);
    }
    assert.equal(
      readPngPixelHex(extraFontPaint.pages[0]!.png, 80, 80),
      "#F8FAFC",
      "Extra font environment observation page 1 clrMap tx1 -> lt1",
    );
    assert.equal(
      readPngPixelHex(extraFontPaint.pages[1]!.png, 80, 80),
      "#DC2626",
      "Extra font environment observation page 2 clrMapOvr + themeOverride",
    );
    assert.equal(
      readPngPixelHex(extraFontPaint.pages[2]!.png, 80, 80),
      "#2563EB",
      "Extra font environment observation page 3 independent theme2 accent1",
    );

    // 2. Actual font-carrying sample (embedFonts: "subset"): pure-file roundtrip recovers embedded TTF from ppt/fonts/*.fntdata.
    const embeddedExec = await runCapabilityScenario(footerPlaceholderScenario);
    const embeddedZip = unzipSync(embeddedExec.primary.pptx);
    assert.ok(
      Object.keys(embeddedZip).some((name) => name.startsWith("ppt/fonts/")),
      "Embedded-font sample must carry ppt/fonts/*.fntdata",
    );
    for (const page of embeddedExec.roundtrip.preview.pages) {
      assert.deepEqual(
        page.errors,
        [],
        `Embedded-font pure-file roundtrip page ${page.page} must paint without extra font environment`,
      );
      assert.ok(page.svg?.includes("<svg"));
    }
  });

  it("distinguishes layout fontSize inheritance from equal-value explicit override across shared read-only inspection and independent editable mutation", async () => {
    const execution = await runCapabilityScenario(
      layoutInheritanceOverrideScenario,
    );

    // 1. Inspect shared read-only roundtrip artifact: slide1 omits sz; slide2 preserves explicit sz="3200".
    const rtZip = unzipSync(execution.roundtrip.pptx);
    const rtLayoutXml = strFromU8(rtZip["ppt/slideLayouts/slideLayout1.xml"]!);
    const rtSlide1Xml = strFromU8(rtZip["ppt/slides/slide1.xml"]!);
    const rtSlide2Xml = strFromU8(rtZip["ppt/slides/slide2.xml"]!);
    assert.match(rtLayoutXml, /sz="3200"/u);
    assert.doesNotMatch(rtSlide1Xml, /sz="3200"/u);
    assert.match(rtSlide2Xml, /sz="3200"/u);

    const rtSlides = collectSlides(execution.roundtrip.importedDocument);
    const rtSlide1Title = rtSlides[0]?.placeholder("title");
    const rtSlide2Title = rtSlides[1]?.placeholder("title");
    assert.ok(rtSlide1Title !== undefined && rtSlide2Title !== undefined);
    assert.equal(
      (rtSlide1Title.props["style"] as Record<string, unknown> | undefined)?.[
        "fontSize"
      ],
      undefined,
      "Read-only imported Slide 1 title must omit local fontSize declaration",
    );
    assert.equal(
      (rtSlide2Title.props["style"] as Record<string, unknown> | undefined)?.[
        "fontSize"
      ],
      "32pt",
      "Read-only imported Slide 2 title must retain explicit equal-value fontSize ('32pt')",
    );

    // 2. Open an independent editable instance, mutate layout title fontSize 32pt -> 20pt, and re-emit.
    const editable = await execution.openEditableRoundtripDocument();
    assert.ok(editable.document instanceof DeckContainer);
    const layoutNode = editable.document.masters[0]?.layouts[0];
    assert.ok(layoutNode instanceof SlideLayoutContainer);
    const currentPlaceholders = layoutNode.props["placeholders"] as Readonly<
      Record<string, LayoutPlaceholderSpec>
    >;
    const currentTitle = currentPlaceholders["title"]!;
    layoutNode.set({
      placeholders: {
        ...currentPlaceholders,
        title: {
          ...currentTitle,
          style: {
            ...currentTitle.style,
            fontSize: "20pt",
          },
          ...(currentTitle.listStyles === undefined
            ? {}
            : {
                listStyles: {
                  ...currentTitle.listStyles,
                  1: {
                    ...currentTitle.listStyles[1],
                    fontSize: "20pt",
                  },
                },
              }),
        },
      },
    });

    const editedResolution = await resolveDocument(editable.document);
    const editedEmit = await emit(editedResolution, { embedFonts: "subset" });
    const editedPaint = await paint(editedResolution);
    const editedValidation = await validatePptx(editedEmit.pptx);
    assert.deepEqual(editedValidation.errors, []);
    assert.equal(
      editedValidation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      undefined,
      "Inherited Slide 1 title continues omitting local fontSize while inheriting 20pt from layout",
    );
    assert.equal(
      editedValidation.slides[1]?.objects[0]?.text?.paragraphs[0]?.runs[0]
        ?.fontSizePt,
      32,
      "Explicit equal-value override Slide 2 title must stay at 32pt after layout edit",
    );
    const editedZip = unzipSync(editedEmit.pptx);
    assert.match(
      strFromU8(editedZip["ppt/slideLayouts/slideLayout1.xml"]!),
      /sz="2000"/u,
    );
    assert.doesNotMatch(
      strFromU8(editedZip["ppt/slides/slide1.xml"]!),
      /sz="/u,
    );
    assert.match(strFromU8(editedZip["ppt/slides/slide2.xml"]!), /sz="3200"/u);

    // Visual confirmation: Slide 1 rendered glyphs change when layout changes 32pt -> 20pt,
    // whereas Slide 2 with equal-value explicit 32pt override renders identically.
    assert.deepEqual(editedPaint.pages[0]?.errors, []);
    assert.deepEqual(editedPaint.pages[1]?.errors, []);
    assert.notEqual(
      editedPaint.pages[0]?.svg,
      execution.roundtrip.preview.pages[0]?.svg,
      "Inherited Slide 1 SVG must update after layout fontSize edit 32pt -> 20pt",
    );
    assert.equal(
      editedPaint.pages[1]?.svg,
      execution.roundtrip.preview.pages[1]?.svg,
      "Explicit equal-value override Slide 2 SVG must stay identical at 32pt",
    );

    // 3. Shared read-only execution.roundtrip must remain untouched at 32pt.
    assert.match(
      strFromU8(
        unzipSync(execution.roundtrip.pptx)[
          "ppt/slideLayouts/slideLayout1.xml"
        ]!,
      ),
      /sz="3200"/u,
    );
  });

  it("isolates a corrupt slide shape with exact fault type, location, and disposition while preserving all healthy slides, objects, and masters", async () => {
    const cleanLayout = defineSlideLayout({
      id: "clean-layout",
      name: "Clean Layout",
      type: "blank",
      preserve: true,
    });
    const sourceDoc = deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "m-healthy",
        name: "Healthy Master",
        preserve: true,
      }).append(slideLayout(cleanLayout)),
      slide({ id: "s1", layout: cleanLayout }).append(
        shape({
          id: "s1-corrupt-target",
          name: "Corrupt Target",
          style: {
            position: "absolute",
            left: 32,
            top: 32,
            width: 120,
            height: 60,
            background: "#EF4444",
          },
        }),
        shape({
          id: "s1-healthy-sibling",
          name: "Healthy Sibling",
          style: {
            position: "absolute",
            left: 200,
            top: 32,
            width: 120,
            height: 60,
            background: "#10B981",
          },
        }),
      ),
      slide({ id: "s2", layout: cleanLayout }).append(
        shape({
          id: "s2-healthy",
          name: "Healthy Slide 2 Shape",
          style: {
            position: "absolute",
            left: 64,
            top: 64,
            width: 160,
            height: 80,
            background: "#2563EB",
          },
        }),
      ),
    );

    const basePptx = (await emit(await resolveDocument(sourceDoc))).pptx;
    const entries = unzipSync(basePptx);
    const slide1Xml = strFromU8(entries["ppt/slides/slide1.xml"]!);
    // Corrupt only the first shape on slide 1 by stripping its required <p:spPr>...</p:spPr>.
    const corruptedSlide1Xml = slide1Xml.replace(/<p:spPr>.*?<\/p:spPr>/u, "");
    assert.notEqual(corruptedSlide1Xml, slide1Xml);
    entries["ppt/slides/slide1.xml"] = strToU8(corruptedSlide1Xml);
    const corruptedBytes = new Uint8Array(zipSync(entries));

    const pendingImported = importDocument(corruptedBytes);
    corruptedBytes.fill(0);
    const imported = await pendingImported;

    // Exact fault type, location, and disposition check.
    expect(imported.report.diagnostics).toHaveLength(1);
    const diag = imported.report.diagnostics[0]!;
    expect(diag.code).toBe("corrupt-part");
    expect(diag.category).toBe("corrupt-input");
    expect(diag.disposition).toBe("omitted");
    expect(diag.location.part).toBe("ppt/slides/slide1.xml");
    expect(diag.location.slideIndex).toBe(0);
    expect(diag.location.xpath).toMatch(/\/p:sp\[1\]$/u);

    // Exact healthy masters, slides, and objects check (any unexpected extra loss fails immediately).
    const recoveredResolution = await resolveDocument(imported.document);
    const recoveredEmit = await emit(recoveredResolution);
    const recoveredValidation = await validatePptx(recoveredEmit.pptx);
    assert.deepEqual(recoveredValidation.errors, []);
    expect(recoveredValidation.masters).toHaveLength(1);
    expect(recoveredValidation.masters?.[0]?.layouts).toHaveLength(1);
    expect(recoveredValidation.slides).toHaveLength(2);
    expect(recoveredValidation.slides[0]?.objects).toHaveLength(1);
    expect(recoveredValidation.slides[0]?.objects[0]?.name).toBe(
      "Healthy Sibling",
    );
    expect(recoveredValidation.slides[1]?.objects).toHaveLength(1);
    expect(recoveredValidation.slides[1]?.objects[0]?.name).toBe(
      "Healthy Slide 2 Shape",
    );

    const recoveredSvg = await paint(recoveredResolution);
    expect(recoveredSvg.pages).toHaveLength(2);
    expect(recoveredSvg.pages[0]?.errors).toEqual([]);
    expect(recoveredSvg.pages[1]?.errors).toEqual([]);
    const recoveredPaint = await paintPng(recoveredResolution);
    expect(recoveredPaint.pages).toHaveLength(2);
    expect(recoveredPaint.pages[0]?.errors).toEqual([]);
    expect(recoveredPaint.pages[1]?.errors).toEqual([]);
    expect(readPngPixelHex(recoveredPaint.pages[0]?.png, 260, 62)).toBe(
      "#10B981",
    );
    expect(readPngPixelHex(recoveredPaint.pages[1]?.png, 144, 104)).toBe(
      "#2563EB",
    );
  });

  it("roundtrips master, layout, and slide footer placeholder letterSpacing (including empty-text endParaRPr slots) with zero unconsumed-xml diagnostics", async () => {
    const layoutWithFooterLetterSpacing = defineSlideLayout({
      id: "footer-ls-layout",
      name: "Footer LetterSpacing Layout",
      type: "obj",
      preserve: true,
      footerPlaceholders: {
        footer: {
          text: "Layout Footer",
          style: {
            position: "absolute",
            left: 200,
            top: 316,
            width: 240,
            height: 24,
            fontFamily: jostFont,
            fontSize: 12,
            color: "#334155",
            letterSpacing: 2.4,
          },
        },
      },
    });

    const sourceDoc = deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "m-footer-ls",
        name: "Footer LetterSpacing Master",
        preserve: true,
        footerPlaceholders: {
          dateTime: {
            text: "2026-11-27",
            style: {
              position: "absolute",
              left: 36,
              top: 316,
              width: 150,
              height: 24,
              fontFamily: jostFont,
              fontSize: 12,
              color: "#475569",
              letterSpacing: 2,
            },
          },
          footer: {
            style: {
              position: "absolute",
              left: 200,
              top: 316,
              width: 240,
              height: 24,
              fontFamily: jostFont,
              fontSize: 12,
              color: "#475569",
              letterSpacing: -1.2,
            },
          },
          slideNumber: {
            style: {
              position: "absolute",
              left: 490,
              top: 316,
              width: 110,
              height: 24,
              fontFamily: jostFont,
              fontSize: 12,
              color: "#0F172A",
              letterSpacing: 0.8,
            },
          },
        },
      }).append(slideLayout(layoutWithFooterLetterSpacing)),
      slide({
        id: "s-footer-inherited",
        layout: layoutWithFooterLetterSpacing,
      }),
      slide({
        id: "s-footer-override",
        layout: layoutWithFooterLetterSpacing,
        dateTime: {
          text: "Q4 2026",
          style: {
            fontFamily: jostFont,
            fontSize: 12,
            color: "#0F172A",
            letterSpacing: 1.6,
          },
        },
        footer: {
          // Empty text emits <a:pPr><a:defRPr> and <a:endParaRPr> without <a:r>.
          text: "",
          style: {
            fontFamily: jostFont,
            fontSize: 12,
            color: "#0F172A",
            letterSpacing: -1.2,
          },
        },
        slideNumber: {
          style: {
            fontFamily: jostFont,
            fontSize: 12,
            color: "#0F172A",
            letterSpacing: 3.2,
          },
        },
      }),
    );

    const emitted = await emit(await resolveDocument(sourceDoc), {
      embedFonts: "subset",
    });
    const imported = await importDocument(emitted.pptx);

    assert.deepEqual(imported.report.diagnostics, []);
    assert.ok(imported.document instanceof DeckContainer);

    const masterPlaceholders = imported.document.masters[0]?.props[
      "placeholders"
    ] as
      | Record<string, { listStyles?: Record<number, Record<string, unknown>> }>
      | undefined;
    assert.equal(
      masterPlaceholders?.["dt"]?.listStyles?.[1]?.["letterSpacing"],
      2,
    );

    const layoutPlaceholders = imported.document.masters[0]?.layouts[0]?.props[
      "placeholders"
    ] as
      | Record<string, { listStyles?: Record<number, Record<string, unknown>> }>
      | undefined;
    assert.equal(
      layoutPlaceholders?.["ftr"]?.listStyles?.[1]?.["letterSpacing"],
      2.4,
    );

    const importedSlides = collectSlides(imported.document);
    const inheritedSlide = importedSlides[0]!;
    assert.equal(
      (inheritedSlide.props["dateTime"] as { style?: Record<string, unknown> })
        ?.style?.["letterSpacing"],
      2,
    );
    assert.equal(
      (inheritedSlide.props["footer"] as { style?: Record<string, unknown> })
        ?.style?.["letterSpacing"],
      2.4,
    );
    assert.equal(
      (
        inheritedSlide.props["slideNumber"] as {
          style?: Record<string, unknown>;
        }
      )?.style?.["letterSpacing"],
      0.8,
    );

    const overrideSlide = importedSlides[1]!;
    assert.equal(
      (overrideSlide.props["dateTime"] as { style?: Record<string, unknown> })
        ?.style?.["letterSpacing"],
      1.6,
    );
    assert.equal(
      (overrideSlide.props["footer"] as { style?: Record<string, unknown> })
        ?.style?.["letterSpacing"],
      -1.2,
    );
    assert.equal(
      (
        overrideSlide.props["slideNumber"] as {
          style?: Record<string, unknown>;
        }
      )?.style?.["letterSpacing"],
      3.2,
    );

    const rebuilt = await emit(await resolveDocument(imported.document), {
      embedFonts: "subset",
    });
    const validated = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validated.errors, []);

    const reimported = await importDocument(rebuilt.pptx);
    assert.deepEqual(reimported.report.diagnostics, []);
  });

  it("isolates invalid and out-of-range @spc on footer placeholders with invalid-xml-value while preserving sibling attributes and slide content", async () => {
    const cleanLayout = defineSlideLayout({
      id: "footer-invalid-spc-layout",
      name: "Footer Invalid Spc Layout",
      type: "blank",
      preserve: true,
    });
    const sourceDoc = deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "m-invalid-spc",
        name: "Invalid Spc Master",
        preserve: true,
      }).append(slideLayout(cleanLayout)),
      slide({
        id: "s-invalid-spc-1",
        layout: cleanLayout,
        dateTime: {
          text: "2026-11-27",
          style: {
            fontFamily: jostFullFamilyFont,
            fontSize: 14,
            fontWeight: "bold",
            fontStyle: "italic",
            color: "#1D4ED8",
            letterSpacing: 2,
          },
        },
        footer: {
          text: "Healthy Footer",
          style: {
            fontFamily: jostFont,
            fontSize: 12,
            color: "#0F172A",
            letterSpacing: 1.6,
          },
        },
        slideNumber: {
          style: {
            fontFamily: jostFont,
            fontSize: 12,
            color: "#0F172A",
            letterSpacing: 0.8,
          },
        },
      }).append(
        shape({
          id: "healthy-shape",
          name: "Healthy Sibling Shape",
          style: {
            position: "absolute",
            left: 48,
            top: 48,
            width: 160,
            height: 60,
            background: "#10B981",
          },
        }),
      ),
      slide({
        id: "s-invalid-spc-2",
        layout: cleanLayout,
        footer: {
          text: "",
          style: {
            fontFamily: jostFont,
            fontSize: 12,
            color: "#334155",
            letterSpacing: -1.2,
          },
        },
      }),
    );

    const basePptx = (await emit(await resolveDocument(sourceDoc))).pptx;
    const entries = unzipSync(basePptx);
    const slide1Xml = strFromU8(entries["ppt/slides/slide1.xml"]!);
    const mutatedSlide1Xml = slide1Xml
      .replace('spc="150"', 'spc="12.5"')
      .replace('spc="60"', 'spc="400001"');
    assert.notEqual(mutatedSlide1Xml, slide1Xml);
    entries["ppt/slides/slide1.xml"] = strToU8(mutatedSlide1Xml);

    const slide2Xml = strFromU8(entries["ppt/slides/slide2.xml"]!);
    // Strip pPr/defRPr so empty-paragraph endParaRPr is the sole run style source, and set out-of-range spc.
    const mutatedSlide2Xml = slide2Xml
      .replace(/<a:pPr>.*?<\/a:pPr>/u, "")
      .replace('spc="-90"', 'spc="-400001"');
    assert.notEqual(mutatedSlide2Xml, slide2Xml);
    entries["ppt/slides/slide2.xml"] = strToU8(mutatedSlide2Xml);

    const mutatedBytes = new Uint8Array(zipSync(entries));
    const pendingImported = importDocument(mutatedBytes);
    mutatedBytes.fill(0);
    const imported = await pendingImported;

    assert.equal(imported.report.diagnostics.length, 3);
    const [diagDt, diagSldNum, diagS2Ftr] = imported.report.diagnostics;
    assert.deepEqual(
      {
        code: diagDt?.code,
        category: diagDt?.category,
        disposition: diagDt?.disposition,
        attributeOrElement:
          diagDt?.code === "invalid-xml-value"
            ? diagDt.attributeOrElement
            : undefined,
        rawValue:
          diagDt?.code === "invalid-xml-value" ? diagDt.rawValue : undefined,
        part: diagDt?.location.part,
        slideIndex: diagDt?.location.slideIndex,
      },
      {
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        attributeOrElement: "@spc",
        rawValue: "12.5",
        part: "ppt/slides/slide1.xml",
        slideIndex: 0,
      },
    );
    assert.ok(diagDt?.location.xpath?.endsWith("/a:rPr/@spc"));

    assert.equal(diagSldNum?.code, "invalid-xml-value");
    assert.equal(diagSldNum?.location.slideIndex, 0);
    if (diagSldNum?.code === "invalid-xml-value") {
      assert.equal(diagSldNum.attributeOrElement, "@spc");
      assert.equal(diagSldNum.rawValue, "400001");
    }
    assert.ok(diagSldNum?.location.xpath?.endsWith("/a:fld/a:rPr/@spc"));

    assert.equal(diagS2Ftr?.code, "invalid-xml-value");
    assert.equal(diagS2Ftr?.location.slideIndex, 1);
    if (diagS2Ftr?.code === "invalid-xml-value") {
      assert.equal(diagS2Ftr.attributeOrElement, "@spc");
      assert.equal(diagS2Ftr.rawValue, "-400001");
    }
    assert.ok(diagS2Ftr?.location.xpath?.endsWith("/a:endParaRPr/@spc"));

    const importedSlides = collectSlides(imported.document);
    const dtStyle = (
      importedSlides[0]?.props["dateTime"] as {
        style?: Record<string, unknown>;
      }
    )?.style;
    assert.equal(dtStyle?.["letterSpacing"], undefined);
    assert.equal(dtStyle?.["fontSize"], "10.5pt");
    assert.equal(dtStyle?.["fontWeight"], "bold");
    assert.equal(dtStyle?.["fontStyle"], "italic");
    assert.equal(dtStyle?.["color"], "#1D4ED8");
    assert.equal(dtStyle?.["fontFamily"], "Jost*");

    const ftrStyle = (
      importedSlides[0]?.props["footer"] as { style?: Record<string, unknown> }
    )?.style;
    assert.equal(ftrStyle?.["letterSpacing"], 1.6);

    const s2FtrStyle = (
      importedSlides[1]?.props["footer"] as { style?: Record<string, unknown> }
    )?.style;
    assert.equal(s2FtrStyle?.["letterSpacing"], undefined);
    assert.equal(s2FtrStyle?.["fontSize"], "9pt");
    assert.equal(s2FtrStyle?.["color"], "#334155");

    const rebuilt = await emit(await resolveDocument(imported.document));
    const validated = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validated.errors, []);
    assert.equal(
      validated.slides[0]?.objects[0]?.name,
      "Healthy Sibling Shape",
    );
  });

  it("preserves inherited eastAsianFontFamily across layout placeholder defRPr emit, paint, and import roundtrip when only fontFamily is declared", async () => {
    const dualScriptTheme = defineTheme({
      name: "DualScript Master Theme",
      fonts: {
        major: jostFont,
        minor: jostFont,
        majorEastAsian: notoScFont,
        minorEastAsian: notoScFont,
      },
    });

    const dualLayout = defineSlideLayout({
      id: "dual-script-layout",
      name: "Dual Script Layout",
      type: "obj",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 48,
            top: 32,
            width: 544,
            height: 64,
            fontFamily: jostFont,
            fontSize: "24pt",
          },
        },
        body: {
          type: "body",
          idx: 1,
          style: {
            position: "absolute",
            left: 48,
            top: 120,
            width: 544,
            height: 180,
          },
          listStyles: {
            1: {
              fontFamily: "major",
              fontSize: "16pt",
            },
          },
        },
      },
    });

    const doc = deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "dual-master",
        name: "Dual Master",
        theme: dualScriptTheme,
        preserve: true,
        textStyles: {
          titleStyle: {
            1: { eastAsianFontFamily: "major" },
          },
          bodyStyle: {
            1: { eastAsianFontFamily: "minor" },
          },
        },
      }).append(slideLayout(dualLayout)),
      slide({
        id: "dual-slide",
        layout: dualLayout,
        placeholders: {
          title: text("Latin Title 中文标题"),
          body: text("Body ABC 中文正文"),
        },
      }),
    );

    const resolved = await resolveDocument(doc);
    const emitted = await emit(resolved);
    const painted = await paint(resolved);
    const validated = await validatePptx(emitted.pptx);
    assert.deepEqual(validated.errors, []);
    assert.deepEqual(painted.pages[0]?.errors, []);

    const zipEntries = unzipSync(emitted.pptx);
    const layoutXmlStr = strFromU8(
      zipEntries["ppt/slideLayouts/slideLayout1.xml"]!,
    );
    assert.match(layoutXmlStr, /<a:latin typeface="Jost\*"/u);
    assert.doesNotMatch(layoutXmlStr, /<a:ea typeface="Jost\*"/u);
    assert.match(layoutXmlStr, /<a:latin typeface="\+mj-lt"\/>/u);
    assert.doesNotMatch(layoutXmlStr, /<a:ea typeface="\+mj-ea"\/>/u);

    const imported = await importDocument(emitted.pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    const importedDeck = imported.document as DeckContainer;
    const importedMaster = importedDeck.masters[0]!;
    assert.equal(importedMaster.theme?.fonts?.major, "Jost*");
    assert.equal(
      importedMaster.theme?.fonts?.majorEastAsian,
      "Noto Sans CJK SC",
    );
    assert.equal(
      importedMaster.theme?.fonts?.minorEastAsian,
      "Noto Sans CJK SC",
    );
    const importedLayout = importedMaster.layouts[0]!;
    (importedMaster.theme as { set?(patch: unknown): void } | undefined)?.set?.(
      {
        fonts: {
          major: jostFont,
          minor: jostFont,
          majorEastAsian: notoScFont,
          minorEastAsian: notoScFont,
        },
      },
    );
    const importedPlaceholders = importedLayout.props[
      "placeholders"
    ] as Readonly<Record<string, LayoutPlaceholderSpec>>;
    const importedTitleSpec = importedPlaceholders["title"];
    const importedBodySpec = importedPlaceholders["body"];
    assert.ok(importedTitleSpec !== undefined);
    assert.ok(importedBodySpec !== undefined);
    assert.equal(importedTitleSpec.style?.eastAsianFontFamily, undefined);
    assert.equal(
      importedBodySpec.listStyles?.[1]?.eastAsianFontFamily,
      undefined,
    );
    (importedLayout as unknown as { set(patch: unknown): void }).set({
      placeholders: {
        ...importedPlaceholders,
        title: {
          ...importedTitleSpec,
          style: {
            ...importedTitleSpec.style,
            fontFamily: jostFont,
          },
          ...(importedTitleSpec.listStyles === undefined
            ? {}
            : {
                listStyles: {
                  ...importedTitleSpec.listStyles,
                  1: {
                    ...importedTitleSpec.listStyles[1],
                    fontFamily: jostFont,
                  },
                },
              }),
        },
      },
    });
    const importedResolved = await resolveDocument(importedDeck);
    const importedPainted = await paint(importedResolved);
    assert.deepEqual(importedPainted.pages[0]?.errors, []);
    assert.ok(importedPainted.pages[0]?.svg?.includes("<svg"));
  });
});
