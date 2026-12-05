import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import {
  createPlaceholderNode,
  type contentPlaceholderMechanism,
} from "@pptxdk/core/capabilities/placeholder";
import {
  deck,
  defineSlideLayout,
  font,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@pptxdk/core/document";
import { CommonContainer, CommonNode } from "@pptxdk/core/kernel";
import { createImporter } from "@pptxdk/core/stages";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Deck,
  Placeholder,
  Slide,
  SlideLayout,
  SlideMaster,
  Text,
} from "../../../adapters.ts";
import type {
  ExhaustiveMechanismVerificationMap,
  MechanismVerificationEntry,
} from "../../../mechanism-verification.ts";

const clearingJost = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const clearedLayout = defineSlideLayout({
  id: "cleared-layout",
  name: "Cleared Layout",
  type: "obj",
  preserve: true,
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 40,
        top: 30,
        width: 600,
        height: 60,
        background: "none",
        boxShadow: "none",
        textShadow: "none",
        flipH: false,
        fontFamily: clearingJost,
      },
    },
    content: {
      type: "obj",
      idx: 1,
      style: {
        position: "absolute",
        left: 40,
        top: 120,
        width: 600,
        height: 300,
        fontFamily: clearingJost,
      },
    },
  },
});

const unpopulatedLayout = defineSlideLayout({
  id: "unpopulated-obj-layout",
  name: "Unpopulated Object Layout",
  type: "obj",
  preserve: true,
  placeholders: {
    content: {
      type: "obj",
      idx: 1,
      style: {
        position: "absolute",
        left: 48,
        top: 96,
        width: 544,
        height: 220,
      },
    },
  },
});

/**
 * Dual-author scenario exercising unpopulated content placeholders (`placeholder` capability)
 * with both inherited layout geometry (`<p:spPr/>`) and explicit local transform overrides.
 */
export const contentPlaceholderRoundtripScenario: CapabilityScenario = {
  id: "mechanism-content-placeholder-roundtrip",
  capability: "placeholder",
  description:
    "Dual-author unpopulated content placeholder scenario verifying omitted <p:txBody>, inherited <p:spPr/> vs local transform, and static preview blanking.",
  visualCheckpoints: [
    "Pages 1 and 2 render clean blank white canvases with zero diagnostics (interactive empty placeholder prompts are omitted in static preview).",
  ],
  nativeCheckpoints: [
    "Slide 1 emits <p:spPr/> without <p:txBody>; Slide 2 retains local transform without <p:txBody>; importedDocument keeps placeholder nodes.",
  ],
  emitOptions: { embedFonts: "full" },
  jsx() {
    return createElement(
      Deck,
      {
        width: 640,
        height: 360,
        theme: { fonts: { major: clearingJost, minor: clearingJost } },
      },
      createElement(
        SlideMaster,
        { id: "ph-master", name: "Placeholder Master", preserve: true },
        createElement(SlideLayout, { layout: unpopulatedLayout }),
      ),
      createElement(
        Slide,
        { id: "unpopulated-inherited", layout: unpopulatedLayout },
        createElement("placeholder" as never, {
          id: "empty-obj",
          placeholder: "content",
        }),
      ),
      createElement(
        Slide,
        { id: "unpopulated-local-box", layout: unpopulatedLayout },
        createElement("placeholder" as never, {
          id: "local-obj",
          placeholder: "content",
          style: {
            position: "absolute",
            left: 96,
            top: 120,
            width: 320,
            height: 140,
          },
        }),
      ),
      createElement(
        SlideMaster,
        {
          id: "cleared-master",
          name: "Cleared Master",
          placeholders: {
            title: {
              type: "title",
              style: {
                position: "absolute",
                left: 40,
                top: 30,
                width: 600,
                height: 60,
                background: "#1E293B",
                boxShadow: {
                  color: "#000000",
                  blur: 6,
                  distance: 4,
                  angle: 90,
                },
                textShadow: {
                  color: "#000000",
                  blur: 4,
                  distance: 2,
                  angle: 90,
                },
                flipH: true,
                fontFamily: clearingJost,
              },
            },
            body: {
              type: "body",
              style: {
                position: "absolute",
                left: 40,
                top: 120,
                width: 600,
                height: 300,
                background: "#E2E8F0",
                boxShadow: {
                  color: "#000000",
                  blur: 8,
                  distance: 4,
                  angle: 90,
                },
                fontFamily: clearingJost,
              },
            },
          },
        },
        createElement(SlideLayout, { layout: clearedLayout }),
      ),
      createElement(
        Slide,
        { id: "cleared", layout: clearedLayout },
        createElement(
          Text,
          {
            id: "slide-title",
            placeholder: "title",
            style: {
              textShadow: "none",
              boxShadow: "none",
              background: "none",
              flipH: false,
            },
          },
          "Cleared Heading",
        ),
        createElement(Placeholder, {
          id: "slide-content",
          placeholder: "content",
          style: {
            background: "none",
            boxShadow: "none",
            border: { color: "#2563EB", width: 2 },
          },
        }),
        createElement(
          Text,
          {
            id: "free-text",
            style: {
              position: "absolute",
              left: 40,
              top: 450,
              width: 300,
              height: 40,
              textShadow: "none",
              fontFamily: clearingJost,
            },
          },
          "Free Text Without Empty EffectLst",
        ),
      ),
    );
  },
  document() {
    return deck({
      width: 640,
      height: 360,
      theme: { fonts: { major: clearingJost, minor: clearingJost } },
    }).append(
      slideMaster({
        id: "ph-master",
        name: "Placeholder Master",
        preserve: true,
      }).append(slideLayout(unpopulatedLayout)),
      slide({ id: "unpopulated-inherited", layout: unpopulatedLayout }).append(
        createPlaceholderNode({ id: "empty-obj", placeholder: "content" }),
      ),
      slide({ id: "unpopulated-local-box", layout: unpopulatedLayout }).append(
        createPlaceholderNode({
          id: "local-obj",
          placeholder: "content",
          style: {
            position: "absolute",
            left: 96,
            top: 120,
            width: 320,
            height: 140,
          },
        }),
      ),
      slideMaster({
        id: "cleared-master",
        name: "Cleared Master",
        placeholders: {
          title: {
            type: "title",
            style: {
              position: "absolute",
              left: 40,
              top: 30,
              width: 600,
              height: 60,
              background: "#1E293B",
              boxShadow: {
                color: "#000000",
                blur: 6,
                distance: 4,
                angle: 90,
              },
              textShadow: {
                color: "#000000",
                blur: 4,
                distance: 2,
                angle: 90,
              },
              flipH: true,
              fontFamily: clearingJost,
            },
          },
          body: {
            type: "body",
            style: {
              position: "absolute",
              left: 40,
              top: 120,
              width: 600,
              height: 300,
              background: "#E2E8F0",
              boxShadow: {
                color: "#000000",
                blur: 8,
                distance: 4,
                angle: 90,
              },
              fontFamily: clearingJost,
            },
          },
        },
      }).append(slideLayout(clearedLayout)),
      slide({ id: "cleared", layout: clearedLayout }).append(
        text("Cleared Heading", {
          id: "slide-title",
          placeholder: "title",
          style: {
            textShadow: "none",
            boxShadow: "none",
            background: "none",
            flipH: false,
          },
        }),
        createPlaceholderNode({
          id: "slide-content",
          placeholder: "content",
          style: {
            background: "none",
            boxShadow: "none",
            border: { color: "#2563EB", width: 2 },
          },
        }),
        text("Free Text Without Empty EffectLst", {
          id: "free-text",
          style: {
            position: "absolute",
            left: 40,
            top: 450,
            width: 300,
            height: 40,
            textShadow: "none",
            fontFamily: clearingJost,
          },
        }),
      ),
    );
  },
  async assert({ pptx, validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 3);
    assert.equal(preview.pages.length, 3);
    for (const page of preview.pages.slice(0, 2)) {
      assert.deepEqual(page.errors, []);
      assert.equal(page.svg?.includes("<path "), false);
    }
    assert.deepEqual(preview.pages[2]?.errors, []);

    const entries = unzipSync(pptx);
    const slideXml = strFromU8(entries["ppt/slides/slide1.xml"]!);
    const corruptedSlideXml = slideXml.replace(/<p:spPr\/>/u, "");
    assert.notEqual(corruptedSlideXml, slideXml);
    entries["ppt/slides/slide1.xml"] = strToU8(corruptedSlideXml);
    const corrupted = new Uint8Array(zipSync(entries));
    const imported = await createImporter(documentCapabilities)(corrupted);
    assert.equal(imported.report.diagnostics.length, 1);
    const diagnostic = imported.report.diagnostics[0]!;
    assert.equal(diagnostic.code, "corrupt-part");
    assert.equal(diagnostic.category, "corrupt-input");
    assert.equal(diagnostic.disposition, "omitted");
    assert.equal(diagnostic.location.part, "ppt/slides/slide1.xml");
    assert.equal(diagnostic.location.slideIndex, 0);
    assert.match(diagnostic.location.xpath ?? "", /\/p:sp(?:\[1\])?$/u);
    const importedSlides = imported.document.children.filter(
      (child): child is CommonNode =>
        child instanceof CommonNode && child.kind === "slide",
    );
    assert.equal(importedSlides.length, 3);
    assert.equal(importedSlides[0]?.children.length, 0);
    assert.equal(importedSlides[1]?.children.length, 1);
    assert.equal(importedSlides[2]?.children.length, 3);
  },
};

export const placeholderMechanismVerifications = {
  "content-placeholder": {
    scenario: contentPlaceholderRoundtripScenario,
    async assertNative({ stage, pptx, validation, importedDocument }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.slides.length, 3);
      assert.deepEqual(
        validation.masters?.map((master) => master.themePart),
        ["ppt/theme/theme1.xml", "ppt/theme/theme2.xml"],
        `${stage} masters must own distinct theme parts`,
      );

      const s1Ph = validation.slides[0]?.objects[0];
      assert.equal(s1Ph?.kind, "shape");
      assert.deepEqual(s1Ph?.placeholder, { type: "obj", idx: 1 });
      assert.equal(s1Ph?.hasLocalTransform, false);
      assert.equal(s1Ph?.text, undefined);

      const s2Ph = validation.slides[1]?.objects[0];
      assert.equal(s2Ph?.kind, "shape");
      assert.deepEqual(s2Ph?.placeholder, { type: "obj", idx: 1 });
      assert.equal(s2Ph?.hasLocalTransform, true);
      assert.deepEqual(s2Ph?.boxEmu, {
        x: 96 * 9525,
        y: 120 * 9525,
        width: 320 * 9525,
        height: 140 * 9525,
      });
      assert.equal(s2Ph?.text, undefined);

      const scenarioEntries = unzipSync(pptx);
      const s1Xml = strFromU8(scenarioEntries["ppt/slides/slide1.xml"]!);
      assert.match(s1Xml, /<p:spPr\/>/u);
      assert.doesNotMatch(s1Xml, /<p:txBody/u);
      const s2Xml = strFromU8(scenarioEntries["ppt/slides/slide2.xml"]!);
      assert.doesNotMatch(s2Xml, /<p:txBody/u);

      const masterXml = strFromU8(
        scenarioEntries["ppt/slideMasters/slideMaster2.xml"]!,
      );
      const layoutXml = strFromU8(
        scenarioEntries["ppt/slideLayouts/slideLayout2.xml"]!,
      );
      const clearedSlideXml = strFromU8(
        scenarioEntries["ppt/slides/slide3.xml"]!,
      );
      assert.match(masterXml, /<a:outerShdw/u);
      assert.match(layoutXml, /<a:effectLst\/>/u);
      const titleShapeXml = clearedSlideXml
        .split("<p:sp>")
        .find((shapeXml) => shapeXml.includes("Cleared Heading"));
      assert.ok(titleShapeXml?.includes("<a:effectLst/>"));
      const freeTextXml = clearedSlideXml
        .split("<p:sp>")
        .find((shapeXml) =>
          shapeXml.includes("Free Text Without Empty EffectLst"),
        );
      assert.ok(freeTextXml !== undefined);
      assert.equal(freeTextXml.includes("<a:effectLst/>"), false);

      if (stage === "roundtrip" && importedDocument !== undefined) {
        const slides = importedDocument.children.filter(
          (child): child is CommonNode =>
            child instanceof CommonNode && child.kind === "slide",
        );
        const importedPh = slides[0]?.children[0];
        assert.ok(importedPh instanceof CommonNode);
        assert.equal(importedPh.kind, "placeholder");
        assert.equal(importedPh.props["placeholder"], "content");

        const importedClearedSlide = slides[2];
        assert.ok(importedClearedSlide !== undefined);
        const importedTitle = importedClearedSlide.children.find(
          (child) =>
            child instanceof CommonNode &&
            child.kind === "text" &&
            child.props["placeholder"] === "title",
        );
        assert.ok(importedTitle instanceof CommonNode);
        const importedTitleStyle = importedTitle.props["style"] as Record<
          string,
          unknown
        >;
        assert.equal(importedTitleStyle["background"], "none");
        assert.equal(importedTitleStyle["boxShadow"], "none");
        assert.equal(importedTitleStyle["textShadow"], "none");
        assert.equal(importedTitleStyle["flipH"], false);
        const importedContent = importedClearedSlide.children.find(
          (child) =>
            child instanceof CommonNode &&
            child.kind === "placeholder" &&
            child.props["placeholder"] === "content",
        );
        assert.ok(importedContent instanceof CommonNode);
        const importedContentStyle = importedContent.props["style"] as Record<
          string,
          unknown
        >;
        assert.equal(importedContentStyle["background"], "none");
        assert.equal(importedContentStyle["boxShadow"], "none");
        assert.deepEqual(
          { ...(importedContentStyle["border"] as Record<string, unknown>) },
          { color: "#2563EB", width: 2 },
        );

        const importedMasters = importedDocument.children.filter(
          (child): child is CommonContainer =>
            child instanceof CommonContainer && child.kind === "slide-master",
        );
        const importedMaster = importedMasters.at(-1);
        assert.ok(importedMaster !== undefined);
        assert.equal(importedMasters.length, 2);
        const importedLayout = importedMaster.children.find(
          (child): child is CommonContainer =>
            child instanceof CommonContainer && child.kind === "slide-layout",
        );
        assert.ok(importedLayout !== undefined);
        const layoutSpec = (importedLayout.props["layout"] ??
          importedLayout.props) as {
          readonly placeholders?: Record<
            string,
            {
              readonly style?: Record<string, unknown>;
              readonly listStyles?: Record<number, Record<string, unknown>>;
            }
          >;
        };
        const layoutTitle = layoutSpec.placeholders?.["title"];
        assert.equal(layoutTitle?.style?.["background"], "none");
        assert.equal(layoutTitle?.style?.["boxShadow"], "none");
        assert.equal(layoutTitle?.style?.["flipH"], false);
        assert.equal(layoutTitle?.listStyles?.[1]?.["textShadow"], "none");
      }
    },
    assertPaint({ initial, roundtrip }) {
      for (const preview of [initial, roundtrip]) {
        assert.equal(preview.pages.length, 3);
        for (const page of preview.pages.slice(0, 2)) {
          assert.deepEqual(page.errors, []);
          assert.ok(page.svg?.includes("<svg"));
          assert.equal(page.svg?.includes("<path "), false);
        }
        const clearedPage = preview.pages[2]!;
        assert.deepEqual(clearedPage.errors, []);
        assert.ok(clearedPage.svg?.includes("<svg"));
      }
    },
  } satisfies MechanismVerificationEntry<typeof contentPlaceholderMechanism>,
} satisfies ExhaustiveMechanismVerificationMap<
  typeof contentPlaceholderMechanism
>;
