import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { paintPng } from "@officedk/pptxdk/node";
import { documentCapabilities } from "@pptxdk/core";
import { footerPlaceholderCapability } from "@pptxdk/core/capabilities/footer-placeholder";
import type { footerPlaceholderMechanism } from "@pptxdk/core/capabilities/footer-placeholder";
import { mastersCapability } from "@pptxdk/core/capabilities/masters";
import {
  deck,
  defineSlideLayout,
  font,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@pptxdk/core/document";
import { CommonNode } from "@pptxdk/core/kernel";
import { defineTheme } from "@pptxdk/core/kernel";
import { createImporter } from "@pptxdk/core/stages";
import { decodePng } from "@pptxdk/preview/png";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import type {
  CapabilityScenario,
  NativeRoundtripAssertContext,
} from "../../../acceptance-runner.ts";
import { Text } from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type { MechanismVerificationEntry } from "../../../mechanism-verification.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const footerTheme = defineTheme({
  name: "Footer Brand Theme",
  fonts: { major: jostFont, minor: jostFont },
});

function countNonWhitePixelsInBand(
  pngBytes: Uint8Array,
  xMin: number,
  xMax: number,
  yMin: number,
  yMax: number,
): number {
  const decoded = decodePng(pngBytes);
  let count = 0;
  for (let y = yMin; y < Math.min(yMax, decoded.height); y += 1) {
    for (let x = xMin; x < Math.min(xMax, decoded.width); x += 1) {
      const idx = (y * decoded.width + x) * 4;
      const r = decoded.data[idx] ?? 255;
      const g = decoded.data[idx + 1] ?? 255;
      const b = decoded.data[idx + 2] ?? 255;
      if (r < 245 || g < 245 || b < 245) count += 1;
    }
  }
  return count;
}

const titleLayout = defineSlideLayout({
  id: "title-layout",
  name: "Title Slide",
  type: "title",
  preserve: true,
  headerFooter: { footer: false, slideNumber: false, dateTime: false },
});

const contentLayout = defineSlideLayout({
  id: "content-layout",
  name: "Title and Content",
  type: "obj",
  preserve: true,
});

const sharedFooterPlaceholders = {
  dateTime: {
    text: "2026-11-22",
    style: {
      position: "absolute" as const,
      left: 36,
      top: 316,
      width: 150,
      height: 24,
      fontFamily: jostFont,
      fontSize: 12,
      color: "#475569" as const,
      align: "left" as const,
      letterSpacing: 2,
    },
  },
  footer: {
    text: "Acme Engineering",
    style: {
      position: "absolute" as const,
      left: 200,
      top: 316,
      width: 240,
      height: 24,
      fontFamily: jostFont,
      fontSize: 12,
      color: "#475569" as const,
      align: "center" as const,
      letterSpacing: 1.6,
    },
  },
  slideNumber: {
    style: {
      position: "absolute" as const,
      left: 490,
      top: 316,
      width: 110,
      height: 24,
      fontFamily: jostFont,
      fontSize: 12,
      color: "#0F172A" as const,
      align: "right" as const,
      letterSpacing: 0.8,
    },
  },
};

export const footerPlaceholderScenario: CapabilityScenario = {
  id: "mechanism-footer-placeholder",
  capability: "footer-placeholder",
  description:
    "SlideMaster footer/date/slideNumber slots with p:hf suppression on title layout, dynamic per-page numbers, and slide override.",
  visualCheckpoints: [
    "Page 1 hides date, footer, and slide number via Title layout headerFooter flags.",
    "Page 2 displays shared date, 'Acme Engineering' footer, and dynamic slide number '2'.",
    "Page 3 overrides footer to 'Quarterly Review' and displays dynamic slide number '3'.",
  ],
  nativeCheckpoints: [
    "Master holds dt/ftr/sldNum slots with xfrm; title layout carries p:hf; active slides materialize dt/ftr/sldNum placeholders cleanly.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360, theme: footerTheme },
      createElement(
        SlideMaster,
        {
          id: "brand",
          name: "Brand Master",
          footerPlaceholders: sharedFooterPlaceholders,
        },
        createElement(SlideLayout, { layout: titleLayout }),
        createElement(SlideLayout, { layout: contentLayout }),
      ),
      createElement(
        Slide,
        { id: "cover", layout: titleLayout },
        createElement(
          Text,
          {
            id: "cover-title",
            style: {
              position: "absolute",
              left: 48,
              top: 120,
              width: 540,
              height: 60,
              fontFamily: jostFont,
              fontSize: 28,
              color: "#0F172A",
            },
          },
          "Cover Slide",
        ),
      ),
      createElement(
        Slide,
        { id: "page-two", layout: contentLayout },
        createElement(
          Text,
          {
            id: "p2-title",
            style: {
              position: "absolute",
              left: 48,
              top: 48,
              width: 540,
              height: 48,
              fontFamily: jostFont,
              fontSize: 24,
              color: "#0F172A",
            },
          },
          "Second Slide",
        ),
      ),
      createElement(
        Slide,
        {
          id: "page-three",
          layout: contentLayout,
          footer: "Quarterly Review",
        },
        createElement(
          Text,
          {
            id: "p3-title",
            style: {
              position: "absolute",
              left: 48,
              top: 48,
              width: 540,
              height: 48,
              fontFamily: jostFont,
              fontSize: 24,
              color: "#0F172A",
            },
          },
          "Third Slide",
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360, theme: footerTheme }).append(
      slideMaster({
        id: "brand",
        name: "Brand Master",
        footerPlaceholders: sharedFooterPlaceholders,
      }).append(slideLayout(titleLayout), slideLayout(contentLayout)),
      slide({ id: "cover", layout: titleLayout }).append(
        text("Cover Slide", {
          id: "cover-title",
          style: {
            position: "absolute",
            left: 48,
            top: 120,
            width: 540,
            height: 60,
            fontFamily: jostFont,
            fontSize: 28,
            color: "#0F172A",
          },
        }),
      ),
      slide({ id: "page-two", layout: contentLayout }).append(
        text("Second Slide", {
          id: "p2-title",
          style: {
            position: "absolute",
            left: 48,
            top: 48,
            width: 540,
            height: 48,
            fontFamily: jostFont,
            fontSize: 24,
            color: "#0F172A",
          },
        }),
      ),
      slide({
        id: "page-three",
        layout: contentLayout,
        footer: "Quarterly Review",
      }).append(
        text("Third Slide", {
          id: "p3-title",
          style: {
            position: "absolute",
            left: 48,
            top: 48,
            width: 540,
            height: 48,
            fontFamily: jostFont,
            fontSize: 24,
            color: "#0F172A",
          },
        }),
      ),
    );
  },
  async assert({ pptx, validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 3);

    const entries = unzipSync(pptx);
    const slideXml = strFromU8(entries["ppt/slides/slide2.xml"]!);
    const mutated = slideXml
      .replace('spc="150"', 'spc="12.5"')
      .replace('spc="120"', 'spc="400001"')
      .replace('spc="60"', 'spc="-400001"');
    assert.notEqual(mutated, slideXml);
    entries["ppt/slides/slide2.xml"] = strToU8(mutated);
    const corrupted = new Uint8Array(zipSync(entries));
    const imported = await createImporter(documentCapabilities)(corrupted);
    assert.equal(imported.report.diagnostics.length, 3);
    for (const diagnostic of imported.report.diagnostics) {
      assert.equal(diagnostic.code, "invalid-xml-value");
      assert.equal(diagnostic.category, "corrupt-input");
      assert.equal(diagnostic.disposition, "omitted");
      assert.equal(diagnostic.location.part, "ppt/slides/slide2.xml");
      assert.equal(diagnostic.location.slideIndex, 1);
      if (diagnostic.code === "invalid-xml-value") {
        assert.equal(diagnostic.attributeOrElement, "@spc");
      }
    }
    const importedSlides = imported.document.children.filter(
      (child): child is CommonNode =>
        child instanceof CommonNode && child.kind === "slide",
    );
    assert.equal(importedSlides.length, 3);
    const importedFooterStyle = (
      importedSlides[1]?.props["footer"] as {
        style?: Record<string, unknown>;
      }
    )?.style;
    assert.equal(importedFooterStyle?.["letterSpacing"], undefined);
    assert.equal(importedFooterStyle?.["color"], "#475569");
  },
};

export const footerPlaceholderMechanismVerifications: {
  readonly "footer-placeholder": MechanismVerificationEntry<
    typeof footerPlaceholderMechanism
  >;
} = {
  "footer-placeholder": {
    scenario: footerPlaceholderScenario,
    assertNative({ stage, validation, pptx }: NativeRoundtripAssertContext) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const master = validation.masters?.[0];
      assert.ok(master, `${stage} master missing`);
      assert.deepEqual(
        master.footerPlaceholders?.map((p) => p.kind),
        ["dt", "ftr", "sldNum"],
      );
      assert.deepEqual(master.layouts[0]?.headerFooter, {
        dateTime: false,
        footer: false,
        slideNumber: false,
      });

      assert.equal(validation.slides.length, 3);
      assert.equal(validation.slides[0]?.footerPlaceholders, undefined);
      const slide2Xml = strFromU8(unzipSync(pptx)["ppt/slides/slide2.xml"]!);
      assert.match(slide2Xml, /spc="150"/u);
      assert.match(slide2Xml, /spc="120"/u);
      assert.match(slide2Xml, /spc="60"/u);

      const s2Ph = validation.slides[1]?.footerPlaceholders ?? [];
      assert.deepEqual(
        s2Ph.map((p) => p.kind),
        ["dt", "ftr", "sldNum"],
      );
      assert.equal(s2Ph.find((p) => p.kind === "dt")?.text, "2026-11-22");
      assert.equal(
        s2Ph.find((p) => p.kind === "ftr")?.text,
        "Acme Engineering",
      );
      assert.equal(
        s2Ph.find((p) => p.kind === "sldNum")?.hasSlideNumberField,
        true,
      );
      assert.equal(s2Ph.find((p) => p.kind === "sldNum")?.text, "2");

      const s3Ph = validation.slides[2]?.footerPlaceholders ?? [];
      assert.equal(
        s3Ph.find((p) => p.kind === "ftr")?.text,
        "Quarterly Review",
      );
      assert.equal(s3Ph.find((p) => p.kind === "sldNum")?.text, "3");
    },
    async assertPaint({
      initial,
      roundtrip,
      initialResolution,
      roundtripResolution,
    }) {
      assert.equal(initial.pages.length, 3);
      assert.equal(roundtrip.pages.length, 3);
      for (const page of [...initial.pages, ...roundtrip.pages]) {
        assert.deepEqual(page.errors, []);
        assert.ok(page.svg?.includes("<svg"));
      }
      assert.notEqual(initial.pages[1]?.svg, initial.pages[2]?.svg);
      assert.notEqual(roundtrip.pages[1]?.svg, roundtrip.pages[2]?.svg);

      const initPng = await paintPng(initialResolution);
      const rtPng = await paintPng(roundtripResolution);
      // Title layout suppresses dt/ftr/sldNum; footer band (y >= 310) stays blank white.
      assert.equal(
        countNonWhitePixelsInBand(initPng.pages[0]!.png!, 20, 620, 312, 344),
        0,
      );
      assert.equal(
        countNonWhitePixelsInBand(rtPng.pages[0]!.png!, 20, 620, 312, 344),
        0,
      );
      // Pages 2 and 3 draw date/footer/slideNumber glyphs in footer band, and differ visually.
      assert.ok(
        countNonWhitePixelsInBand(initPng.pages[1]!.png!, 20, 620, 312, 344) >
          20,
      );
      assert.ok(
        countNonWhitePixelsInBand(rtPng.pages[2]!.png!, 20, 620, 312, 344) > 20,
      );
      assert.notDeepEqual(initPng.pages[1]?.png, initPng.pages[2]?.png);
      assert.notDeepEqual(rtPng.pages[1]?.png, rtPng.pages[2]?.png);
    },
  },
};

const footerInheritanceLayout = defineSlideLayout({
  id: "footer-inherit-layout",
  name: "Footer Inherit Layout",
  type: "obj",
  preserve: true,
  footerPlaceholders: {
    footer: { text: "Inherited layout footer" },
  },
});

const footerOverrideLayout = defineSlideLayout({
  id: "footer-override-layout",
  name: "Footer Override Layout",
  type: "obj",
  preserve: true,
  footerPlaceholders: {
    footer: {
      text: "Layout footer",
      style: { verticalAlign: "bottom" },
    },
  },
});

/**
 * Master footer body properties flow to layouts and slides by inheritance while an explicit layout
 * override keeps its own anchor, matching the native placeholder inheritance chain.
 */
export const footerBodyInheritanceScenario: CapabilityScenario = {
  id: "footer-placeholder-body-inheritance",
  capability: "footer-placeholder",
  description:
    "Master footer body properties inherited by layouts and slides with an explicit layout override.",
  visualCheckpoints: [
    "The slide renders the inherited footer text without preview errors.",
  ],
  nativeCheckpoints: [
    "The master footer body fixes wrap and vertical anchor; layout and slide bodies inherit instead of restating them, and an explicit layout override writes its anchor.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360, theme: footerTheme },
      createElement(
        SlideMaster,
        {
          id: "footer-body-master",
          name: "Footer Body Master",
          footerPlaceholders: {
            footer: {
              text: "Master footer",
              style: { verticalAlign: "middle" },
            },
          },
        },
        createElement(SlideLayout, { layout: footerInheritanceLayout }),
        createElement(SlideLayout, { layout: footerOverrideLayout }),
      ),
      createElement(Slide, {
        id: "footer-body-slide",
        layout: footerInheritanceLayout,
        footer: "Slide footer",
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360, theme: footerTheme }).append(
      slideMaster({
        id: "footer-body-master",
        name: "Footer Body Master",
        footerPlaceholders: {
          footer: {
            text: "Master footer",
            style: { verticalAlign: "middle" },
          },
        },
      }).append(
        slideLayout(footerInheritanceLayout),
        slideLayout(footerOverrideLayout),
      ),
      slide({
        id: "footer-body-slide",
        layout: footerInheritanceLayout,
        footer: "Slide footer",
      }),
    );
  },
  assert({ pptx, validation }) {
    assert.equal(validation.errors.length, 0);
    const parts = unzipSync(pptx);
    const footerBody = (part: string): string => {
      const xml = strFromU8(parts[part]!);
      const match =
        /<p:ph type="ftr"[^>]*\/>[\s\S]*?<p:txBody>(<a:bodyPr[^>]*\/>|<a:bodyPr[^>]*>[\s\S]*?<\/a:bodyPr>)/u.exec(
          xml,
        );
      assert.ok(match, `Expected a footer placeholder text body in ${part}`);
      return match[1]!;
    };
    assert.match(
      footerBody("ppt/slideMasters/slideMaster1.xml"),
      /<a:bodyPr [^>]*wrap="square"/u,
    );
    assert.match(
      footerBody("ppt/slideMasters/slideMaster1.xml"),
      /<a:noAutofit\/>/u,
    );
    assert.equal(
      footerBody("ppt/slideLayouts/slideLayout1.xml"),
      "<a:bodyPr/>",
    );
    assert.equal(footerBody("ppt/slides/slide1.xml"), "<a:bodyPr/>");
    assert.match(
      footerBody("ppt/slideLayouts/slideLayout2.xml"),
      /<a:bodyPr anchor="b"\/>/u,
    );
  },
};

const capabilityLayout = defineSlideLayout({
  id: "footer-capability-layout",
  name: "Footer Capability Layout",
  type: "blank",
  preserve: true,
});

/**
 * Master footer slots are only read when the footer capability owns them; with the masters
 * capability alone the native date field is reported as an unsupported mechanism.
 */
export const footerCapabilityOwnershipScenario: CapabilityScenario = {
  id: "footer-placeholder-capability-ownership",
  capability: "footer-placeholder",
  description:
    "Master date footer slot imported with and without the footer capability.",
  visualCheckpoints: [
    "The slide renders its footer date field without preview errors.",
  ],
  nativeCheckpoints: [
    "Importing with the footer capability keeps the master footerPlaceholders date format; importing with masters alone reports an unsupported text-field mechanism.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360, theme: footerTheme },
      createElement(
        SlideMaster,
        {
          id: "cap-master",
          name: "Capability Master",
          footerPlaceholders: {
            dateTime: { format: "datetime1" },
          },
        },
        createElement(SlideLayout, { layout: capabilityLayout }),
      ),
      createElement(Slide, { id: "cap-slide", layout: capabilityLayout }),
    );
  },
  document() {
    return deck({ width: 640, height: 360, theme: footerTheme }).append(
      slideMaster({
        id: "cap-master",
        name: "Capability Master",
        footerPlaceholders: {
          dateTime: { format: "datetime1" },
        },
      }).append(slideLayout(capabilityLayout)),
      slide({ id: "cap-slide", layout: capabilityLayout }),
    );
  },
  async assert({ pptx }) {
    const mastersOnly = await createImporter([mastersCapability])(pptx);
    assert.ok(
      mastersOnly.report.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.mechanismHint?.startsWith("text-field:"),
      ),
      "Master footer date fields require the footer capability",
    );
    const withFooter = await createImporter([
      mastersCapability,
      footerPlaceholderCapability,
    ])(pptx);
    assert.equal(
      withFooter.report.diagnostics.some(
        (diagnostic) => diagnostic.code === "unsupported-mechanism",
      ),
      false,
    );
  },
};
