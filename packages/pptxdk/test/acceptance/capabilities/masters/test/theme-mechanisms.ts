import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { defineSlideLayout, font } from "@officedk/pptxdk";
import { defaultColorMap, defineTheme } from "@officedk/pptxdk";
import { paintPng } from "@officedk/pptxdk/node";
import {
  deck,
  shape,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";

import { decodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Shape } from "../../../adapters.ts";
import { Text } from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const invertedColorMap = {
  ...defaultColorMap,
  bg1: "dk1",
  tx1: "lt1",
  bg2: "dk2",
  tx2: "lt2",
} as const;

const alphaTheme = defineTheme({
  name: "Brand Alpha",
  colors: {
    dk1: "#111827",
    lt1: "#F8FAFC",
    dk2: "#1E293B",
    lt2: "#E2E8F0",
    accent1: "#2563EB",
    accent2: "#059669",
  },
  fonts: { major: jostFont, minor: jostFont },
});

const betaEqualTheme = defineTheme({
  name: "Brand Alpha",
  colors: {
    dk1: "#111827",
    lt1: "#F8FAFC",
    dk2: "#1E293B",
    lt2: "#E2E8F0",
    accent1: "#2563EB",
    accent2: "#059669",
  },
  fonts: { major: jostFont, minor: jostFont },
});

const alphaDefaultLayout = defineSlideLayout({
  id: "alpha-default",
  name: "Alpha Default",
  type: "title",
  placeholders: {
    title: {
      type: "title",
      style: { fontFamily: "major" },
    },
  },
});

const alphaOverrideLayout = defineSlideLayout({
  id: "alpha-ovr",
  name: "Alpha Overridden",
  type: "blank",
  colorMapOverride: { ...defaultColorMap, tx1: "accent2" },
  themeOverride: { colors: { accent2: "#DC2626" } },
});

const betaLayout = defineSlideLayout({
  id: "beta-blank",
  name: "Beta Blank",
  type: "blank",
});

function readPngPixelHex(pngBytes: Uint8Array, x: number, y: number): string {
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

export const nativeThemesRoundtripScenario: CapabilityScenario = {
  id: "mechanism-native-theme-clrMap-override",
  capability: "masters",
  description:
    "Multi-master themes, equal-value independent theme parts, master clrMap inversion, layout clrMapOvr, layout/slide themeOverride roundtrip, and master East Asian font slots with layout inheritance.",
  visualCheckpoints: [
    "Page 1 shape resolves tx1 through inverted master clrMap (tx1 -> lt1 = #F8FAFC) while text uses accent1 (#2563EB).",
    "Page 2 shape resolves tx1 through layout clrMapOvr + layout themeOverride (tx1 -> accent2 = #DC2626) while text uses slide themeOverride accent1 (#9333EA).",
    "Page 3 uses independent theme2 accent1 (#2563EB) and default clrMap tx1 (#111827).",
  ],
  nativeCheckpoints: [
    "Two equal-value Theme instances emit distinct theme1.xml and theme2.xml, preserve clrMap, clrMapOvr, and themeOverride parts across roundtrip.",
    "Master title levels follow the theme East Asian slot (+mj-ea) while an author-specified East Asian face stays literal; layout levels inherit without restating <a:ea>, matching ordinary text runs.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        {
          id: "master-alpha",
          name: "Master Alpha",
          theme: alphaTheme,
          colorMap: invertedColorMap,
          textStyles: {
            titleStyle: { 1: { fontFamily: "major" } },
            bodyStyle: {
              1: {
                fontFamily: "major",
                eastAsianFontFamily: "Noto Serif CJK SC",
              },
            },
          },
        },
        createElement(SlideLayout, { layout: alphaDefaultLayout }),
        createElement(SlideLayout, { layout: alphaOverrideLayout }),
      ),
      createElement(
        SlideMaster,
        {
          id: "master-beta",
          name: "Master Beta",
          theme: betaEqualTheme,
          textStyles: {
            titleStyle: {
              1: { textStroke: { color: "#008000", width: 2 } },
              2: { fontFamily: "Arial" },
            },
          },
          placeholders: {
            title: { type: "title" },
          },
        },
        createElement(SlideLayout, { layout: betaLayout }),
      ),
      createElement(
        Slide,
        { id: "s1-clr-map", layout: alphaDefaultLayout },
        createElement(Shape, {
          id: "box-tx1",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "tx1",
          },
        }),
        createElement(
          Text,
          {
            id: "text-acc1",
            style: {
              position: "absolute",
              left: 40,
              top: 140,
              width: 240,
              height: 40,
              color: "accent1",
              fontFamily: "major",
              fontSize: 18,
            },
          },
          "Master clrMap Slide",
        ),
      ),
      createElement(
        Slide,
        {
          id: "s2-theme-ovr",
          layout: alphaOverrideLayout,
          themeOverride: { colors: { accent1: "#9333EA" } },
        },
        createElement(Shape, {
          id: "box-ovr-tx1",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "tx1",
          },
        }),
        createElement(
          Text,
          {
            id: "text-ovr-acc1",
            style: {
              position: "absolute",
              left: 40,
              top: 140,
              width: 240,
              height: 40,
              color: "accent1",
              fontFamily: "minor",
              fontSize: 18,
            },
          },
          "ThemeOverride Slide",
        ),
      ),
      createElement(
        Slide,
        { id: "s3-beta", layout: betaLayout },
        createElement(Shape, {
          id: "box-beta-acc1",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "accent1",
          },
        }),
        createElement(
          Text,
          {
            id: "text-beta-tx1",
            style: {
              position: "absolute",
              left: 40,
              top: 140,
              width: 240,
              height: 40,
              color: "tx1",
              fontFamily: "minor",
              fontSize: 18,
            },
          },
          "Independent Theme Slide",
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "master-alpha",
        name: "Master Alpha",
        theme: alphaTheme,
        colorMap: invertedColorMap,
        textStyles: {
          titleStyle: { 1: { fontFamily: "major" } },
          bodyStyle: {
            1: {
              fontFamily: "major",
              eastAsianFontFamily: "Noto Serif CJK SC",
            },
          },
        },
      }).append(
        slideLayout(alphaDefaultLayout),
        slideLayout(alphaOverrideLayout),
      ),
      slideMaster({
        id: "master-beta",
        name: "Master Beta",
        theme: betaEqualTheme,
        textStyles: {
          titleStyle: {
            1: { textStroke: { color: "#008000", width: 2 } },
            2: { fontFamily: "Arial" },
          },
        },
        placeholders: {
          title: { type: "title" },
        },
      }).append(slideLayout(betaLayout)),
      slide({ id: "s1-clr-map", layout: alphaDefaultLayout }).append(
        shape({
          id: "box-tx1",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "tx1",
          },
        }),
        text("Master clrMap Slide", {
          id: "text-acc1",
          style: {
            position: "absolute",
            left: 40,
            top: 140,
            width: 240,
            height: 40,
            color: "accent1",
            fontFamily: "major",
            fontSize: 18,
          },
        }),
      ),
      slide({
        id: "s2-theme-ovr",
        layout: alphaOverrideLayout,
        themeOverride: { colors: { accent1: "#9333EA" } },
      }).append(
        shape({
          id: "box-ovr-tx1",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "tx1",
          },
        }),
        text("ThemeOverride Slide", {
          id: "text-ovr-acc1",
          style: {
            position: "absolute",
            left: 40,
            top: 140,
            width: 240,
            height: 40,
            color: "accent1",
            fontFamily: "minor",
            fontSize: 18,
          },
        }),
      ),
      slide({ id: "s3-beta", layout: betaLayout }).append(
        shape({
          id: "box-beta-acc1",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "accent1",
          },
        }),
        text("Independent Theme Slide", {
          id: "text-beta-tx1",
          style: {
            position: "absolute",
            left: 40,
            top: 140,
            width: 240,
            height: 40,
            color: "tx1",
            fontFamily: "minor",
            fontSize: 18,
          },
        }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.masters?.length, 2);
    assert.equal(validation.masters?.[0]?.themePart, "ppt/theme/theme1.xml");
    assert.equal(validation.masters?.[1]?.themePart, "ppt/theme/theme2.xml");
    assert.equal(validation.slides.length, 3);
  },
};

export const themeMechanismVerifications: Pick<
  ExhaustiveMechanismVerificationMap,
  "native-theme" | "color-map" | "theme-override"
> = {
  "native-theme": {
    scenario: nativeThemesRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.masters?.length, 2, `${stage} master count`);
      assert.equal(validation.masters?.[0]?.themePart, "ppt/theme/theme1.xml");
      assert.equal(validation.masters?.[1]?.themePart, "ppt/theme/theme2.xml");
      assert.equal(
        validation.masters?.[0]?.theme?.colors.accent1,
        "#2563EB",
        `${stage} theme1 accent1`,
      );
      assert.equal(
        validation.masters?.[1]?.theme?.colors.accent1,
        "#2563EB",
        `${stage} theme2 accent1`,
      );
      const parts = unzipSync(pptx);
      assert.ok(parts["ppt/theme/theme1.xml"], `${stage} theme1.xml exists`);
      assert.ok(parts["ppt/theme/theme2.xml"], `${stage} theme2.xml exists`);
      const masterXml = strFromU8(parts["ppt/slideMasters/slideMaster1.xml"]!);
      const titleSlot =
        /<p:titleStyle><a:lvl1pPr><a:defRPr><a:latin typeface="([^"]+)"\/><a:ea typeface="([^"]+)"\/>/u.exec(
          masterXml,
        );
      assert.ok(
        titleSlot,
        `${stage} master title level must write Latin and East Asian slots`,
      );
      assert.equal(titleSlot[1], "+mj-lt", `${stage} title Latin slot`);
      assert.equal(
        titleSlot[2],
        "+mj-ea",
        `${stage} title level follows the theme East Asian slot`,
      );
      const bodySlot =
        /<p:bodyStyle><a:lvl1pPr><a:defRPr><a:latin typeface="\+mj-lt"\/><a:ea typeface="([^"]+)"\/>/u.exec(
          masterXml,
        );
      assert.ok(
        bodySlot,
        `${stage} master body level must write Latin and East Asian slots`,
      );
      assert.equal(
        bodySlot[1],
        "Noto Serif CJK SC",
        `${stage} author-specified East Asian face stays literal`,
      );
      const themeXml = strFromU8(parts["ppt/theme/theme1.xml"]);
      if (stage === "initial") {
        assert.match(
          themeXml,
          /<a:latin typeface="Jost\*" panose="00000000000000000000" pitchFamily="2"\/>/u,
          `${stage} theme Latin slot keeps font metadata`,
        );
      }
      assert.match(
        themeXml,
        /<a:ln w="6350">/u,
        `${stage} theme format scheme keeps the native default line width`,
      );
      const master2Xml = strFromU8(parts["ppt/slideMasters/slideMaster2.xml"]!);
      assert.match(
        master2Xml,
        /<a:lvl1pPr><a:defRPr><a:ln w="\d+"><a:solidFill><a:srgbClr val="008000"\/><\/a:solidFill><\/a:ln><\/a:defRPr><\/a:lvl1pPr>/u,
        `${stage} level with only a stroke keeps the stroke line`,
      );
      const levelEa =
        /<a:lvl2pPr><a:defRPr><a:latin typeface="Arial"\/><a:ea typeface="([^"]+)"\/>/u.exec(
          master2Xml,
        );
      assert.ok(
        levelEa,
        `${stage} level default run writes an East Asian slot`,
      );
      assert.ok(
        levelEa[1]!.length > 0,
        `${stage} level East Asian slot typeface`,
      );
      assert.match(
        master2Xml,
        /<p:ph type="title"\/>[\s\S]*?<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"\/>/u,
        `${stage} master root placeholder fixes wrap and anchor defaults`,
      );
      const layoutXml = strFromU8(parts["ppt/slideLayouts/slideLayout1.xml"]!);
      assert.match(
        layoutXml,
        /<a:defRPr><a:latin typeface="\+mj-lt"\/><a:cs typeface="\+mj-cs"\/><\/a:defRPr>/u,
        `${stage} layout level keeps inheriting the master East Asian slot`,
      );
      assert.doesNotMatch(
        layoutXml,
        /<a:ea /u,
        `${stage} layout level must not restate the East Asian slot`,
      );
      const slide1Xml = strFromU8(parts["ppt/slides/slide1.xml"]!);
      const run =
        /<a:r><a:rPr[^>]*>([\s\S]*?)<\/a:rPr><a:t xml:space="preserve">Master clrMap Slide<\/a:t>/u.exec(
          slide1Xml,
        );
      assert.ok(run, `${stage} slide1 free-text run must be present`);
      const runSlot = /<a:ea typeface="([^"]+)"[^>]*\/>/u.exec(run[1]!);
      assert.equal(
        runSlot?.[1],
        titleSlot[2],
        `${stage} ordinary text run matches the master level slot`,
      );
      const s3 = validation.slides[2];
      assert.equal(
        s3?.objects[1]?.text?.paragraphs[0]?.runs[0]?.color,
        "#111827",
      );
    },
    async assertPaint({ initial, roundtrip, initialResolution }) {
      assert.equal(initial.pages.length, 3);
      assert.deepEqual(initial.pages[2]?.errors, []);
      assert.ok(initial.pages[2]?.svg?.includes('fill="#2563EB"'));
      const pngResult = await paintPng(initialResolution);
      const png = pngResult.pages[2]?.png;
      assert.ok(png instanceof Uint8Array);
      assert.equal(readPngPixelHex(png, 80, 80), "#2563EB");
      // Pure-file roundtrip without embedded fonts: native theme declarations survive (assertNative),
      // while static preview reports preview-missing-font without external font reattachment.
      assert.equal(roundtrip.pages.length, 3);
      assert.equal(roundtrip.pages[2]?.svg, undefined);
      assert.ok(
        roundtrip.pages[2]?.errors.some(
          (err) => err.code === "preview-missing-font",
        ),
        "Pure-file roundtrip without embedded font must report preview-missing-font",
      );
    },
  },
  "color-map": {
    scenario: nativeThemesRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.masters?.[0]?.colorMap?.tx1, "lt1");
      assert.equal(validation.masters?.[0]?.colorMap?.bg1, "dk1");
      assert.equal(validation.masters?.[1]?.colorMap?.tx1, "dk1");
      const layoutOvr = validation.masters?.[0]?.layouts[1]?.colorMapOverride;
      assert.ok(typeof layoutOvr === "object" && layoutOvr !== null);
      assert.equal(layoutOvr.tx1, "accent2");
      const parts = unzipSync(pptx);
      const slide1Xml = strFromU8(parts["ppt/slides/slide1.xml"]!);
      assert.match(slide1Xml, /<a:schemeClr val="tx1"\/>/u);
      assert.equal(
        validation.slides[0]?.objects[1]?.text?.paragraphs[0]?.runs[0]?.color,
        "#2563EB",
      );
    },
    async assertPaint({ initial, roundtrip, initialResolution }) {
      assert.equal(initial.pages.length, 3);
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes('fill="#F8FAFC"'));
      const pngResult = await paintPng(initialResolution);
      const png = pngResult.pages[0]?.png;
      assert.ok(png instanceof Uint8Array);
      assert.equal(readPngPixelHex(png, 80, 80), "#F8FAFC");
      // Pure-file roundtrip without embedded fonts: native colorMap declarations survive (assertNative),
      // while static preview reports preview-missing-font without external font reattachment.
      assert.equal(roundtrip.pages.length, 3);
      assert.equal(roundtrip.pages[0]?.svg, undefined);
      assert.ok(
        roundtrip.pages[0]?.errors.some(
          (err) => err.code === "preview-missing-font",
        ),
        "Pure-file roundtrip without embedded font must report preview-missing-font",
      );
    },
  },
  "theme-override": {
    scenario: nativeThemesRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const layout2 = validation.masters?.[0]?.layouts[1];
      assert.ok(layout2?.themeOverridePart);
      assert.equal(layout2?.themeOverride?.colors?.accent2, "#DC2626");
      const slide2 = validation.slides[1];
      assert.ok(slide2?.themeOverridePart);
      assert.equal(slide2?.themeOverride?.colors?.accent1, "#9333EA");
      assert.equal(
        slide2?.objects[1]?.text?.paragraphs[0]?.runs[0]?.color,
        "#9333EA",
      );
      const parts = unzipSync(pptx);
      assert.ok(parts[layout2.themeOverridePart]);
      assert.ok(parts[slide2.themeOverridePart]);
    },
    async assertPaint({ initial, roundtrip, initialResolution }) {
      assert.equal(initial.pages.length, 3);
      assert.deepEqual(initial.pages[1]?.errors, []);
      assert.ok(initial.pages[1]?.svg?.includes('fill="#DC2626"'));
      const pngResult = await paintPng(initialResolution);
      const png = pngResult.pages[1]?.png;
      assert.ok(png instanceof Uint8Array);
      assert.equal(readPngPixelHex(png, 80, 80), "#DC2626");
      // Pure-file roundtrip without embedded fonts: native themeOverride declarations survive (assertNative),
      // while static preview reports preview-missing-font without external font reattachment.
      assert.equal(roundtrip.pages.length, 3);
      assert.equal(roundtrip.pages[1]?.svg, undefined);
      assert.ok(
        roundtrip.pages[1]?.errors.some(
          (err) => err.code === "preview-missing-font",
        ),
        "Pure-file roundtrip without embedded font must report preview-missing-font",
      );
    },
  },
};
