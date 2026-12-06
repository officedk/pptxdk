import assert from "node:assert/strict";

import {
  BuildError,
  CapabilityError,
  backgroundValueSchema,
  borderObjectSchema,
  borderValueSchema,
  boxShadowValueSchema,
  colorMapOverrideSchema,
  colorMapSchema,
  defaultColorMap,
  defaultTheme,
  defineTheme,
  formatSchemeSchema,
  isTheme,
  isThemeFontSlot,
  resolve,
  textStyleSchema,
  themeFontSlotSchema,
  themeInputSchema,
  themeOverrideSchema,
  themeSchema,
  type BackgroundValue,
  type BorderObject,
  type BorderValue,
  type BoxShadowValue,
  type ColorMap,
  type ColorMapOverride,
  type FormatScheme,
  type HexColor,
  type TextStyle,
  type Theme,
  type ThemeInput,
  type ThemeOverride,
} from "@officedk/pptxdk";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

describe("Slice 2: theme, color, font, and textStyle Zod schemas", () => {
  it("validates colors, fonts, borders, shadows, gradients, and text styles through public schemas", () => {
    assert.equal(themeFontSlotSchema.parse("minor"), "minor");
    assert.equal(isThemeFontSlot("major"), true);
    assert.equal(isThemeFontSlot("body"), false);

    const bgSolid: BackgroundValue = backgroundValueSchema.parse("#FFFFFF");
    const bgGrad: BackgroundValue = backgroundValueSchema.parse({
      type: "linear-gradient",
      angle: 90,
      stops: [{ color: "#112233", position: 0.5 }],
    });
    assert.equal(bgSolid, "#FFFFFF");
    assert.ok(typeof bgGrad === "object" && "type" in bgGrad);
    assert.equal(bgGrad.type, "linear-gradient");

    const borderObj: BorderObject = borderObjectSchema.parse({
      color: "#000000",
      width: 1,
      style: "dashed",
    });
    const borderVal: BorderValue = borderValueSchema.parse(borderObj);
    const borderNone: BorderValue = borderValueSchema.parse("none");
    const shadowNone: BoxShadowValue = boxShadowValueSchema.parse("none");
    assert.deepEqual(borderVal, borderObj);
    assert.equal(borderNone, "none");
    assert.equal(shadowNone, "none");

    const style: TextStyle = textStyleSchema.parse({
      fontFamily: "Jost",
      fontSize: "32pt",
      fontWeight: "bold",
      fontStyle: "italic",
      color: "#112233",
      lineHeight: "140%",
      verticalAlign: "middle",
      align: "center",
      spacingAfter: 8,
      letterSpacing: 1.5,
      textTransform: "uppercase",
      textDecoration: "underline",
      textShadow: { color: "#000000", blur: 4, distance: 2, angle: 45 },
      textWrap: "nowrap",
      lang: "en-US",
    });
    assert.equal(style.fontSize, "32pt");
    assert.equal(style.lineHeight, "140%");

    for (const size of ["32pt", 32, "32px"] as const) {
      assert.equal(textStyleSchema.parse({ fontSize: size }).fontSize, size);
    }
    for (const lineHeight of ["36pt", 36, "36px", "140%"] as const) {
      assert.equal(
        textStyleSchema.parse({ lineHeight }).lineHeight,
        lineHeight,
      );
    }
    assert.equal(
      textStyleSchema.safeParse({ fontSize: "20em" }).success,
      false,
    );
    assert.equal(
      textStyleSchema.safeParse({ fontWeight: 400.5 }).success,
      false,
    );
    assert.equal(
      textStyleSchema.safeParse({ textTransform: "lowercase" }).success,
      false,
    );
    assert.equal(
      textStyleSchema.safeParse({ lang: "not valid!" }).success,
      false,
    );
  });

  it("rejects invalid text style values through resolve diagnostics", async () => {
    for (const style of [
      { fontFamily: "" },
      { fontSize: 0 },
      { fontSize: "6000pt" },
      { fontWeight: 400.5 },
      { fontStyle: "oblique" },
      { color: "ink" },
      { lineHeight: "13201%" },
      { verticalAlign: "baseline" },
      { align: "start" },
      { spacingAfter: -1 },
      { letterSpacing: 10_000 },
      { textTransform: "lowercase" },
      { textDecoration: "overline" },
      { textWrap: "balance" },
      { lang: "not valid!" },
    ]) {
      await assert.rejects(
        resolve(
          deck({ width: 320, height: 180 }).append(
            slide({ id: "s1" }).append(
              text("Invalid", {
                id: "t1",
                style: style as never,
              }),
            ),
          ),
        ),
        (error: unknown) => {
          assert(error instanceof BuildError);
          assert.equal(error.diagnostics[0]?.path, "deck/slide[s1]/text[t1]");
          return true;
        },
      );
    }
  });

  it("validates closed ThemeInput, Theme, and ThemeOverride narrowing", () => {
    const input: ThemeInput = themeInputSchema.parse({
      name: "Brand",
      colors: { accent1: " #abc ", accent2: "#1a2b3c" },
      fonts: { major: "Aptos Display", minor: "Aptos" },
    });
    assert.equal(input.colors?.accent1, "#AABBCC");
    assert.equal(input.colors?.accent2, "#1A2B3C");
    const theme: Theme = themeSchema.parse(defineTheme(input));
    assert.equal(theme.name, "Brand");
    assert.equal(theme.colors.dk1, "#000000");
    assert.equal(theme.colors.accent1, "#AABBCC");
    assert.equal(theme.colors.accent2, "#1A2B3C");

    for (const badThemeInput of [
      { colors: { followHlink: "#112233" } },
      { colors: { tileAccent: "#112233" } },
      { colors: { accent1: "#11223380" } },
      { colors: { accent1: "#1234" } },
      { colors: { dk1: "accent1" } },
      { colors: { accent1: { slot: "accent1", lumMod: 0.5 } } },
      { fonts: { minro: "Aptos" } },
      { fonts: { mono: "Consolas" } },
      { fonts: { major: "major" } },
      { fonts: { minor: "MINOR" } },
      { fonts: { major: "+mj-lt" } },
      { fonts: { minor: "+mn-ea" } },
      { fonts: { major: { family: "major" } } },
      { fonts: { minor: { family: "+mn-lt" } } },
    ]) {
      assert.equal(themeInputSchema.safeParse(badThemeInput).success, false);
      assert.throws(
        () => defineTheme(badThemeInput as never),
        (error: unknown) => {
          assert(error instanceof CapabilityError);
          assert.equal(error.code, "invalid-theme");
          return true;
        },
      );
    }

    for (const badOverride of [
      { colors: { followHlink: "#112233" } },
      { colors: { accent1: "#11223380" } },
      { colors: { dk1: "accent2" } },
      { fonts: { mono: "Consolas" } },
      { fonts: { major: "major" } },
      { fonts: { minor: "+mn-lt" } },
    ]) {
      assert.equal(themeOverrideSchema.safeParse(badOverride).success, false);
    }
  });

  it("preserves Theme instance identity, supports .set() normalization, and guards defaultTheme", () => {
    const brand = defineTheme({
      name: "Brand A",
      colors: { accent1: "#112233", accent2: "#abc" },
      fonts: { major: "Aptos Display" },
    });
    assert.equal(isTheme(brand), true);
    assert.equal(isTheme(defaultTheme), true);
    assert.equal(isTheme({ name: "Plain", colors: {}, fonts: {} }), false);
    assert.equal(brand.colors.accent2, "#AABBCC");

    const same = brand.set({
      name: "Brand A v2",
      colors: { accent1: " #aa0000 " as HexColor },
      fonts: { minor: "Jost*" },
    });
    assert.equal(same, brand);
    assert.equal(brand.name, "Brand A v2");
    assert.equal(brand.colors.accent1, "#AA0000");
    assert.equal(brand.colors.accent2, "#AABBCC");
    assert.equal(brand.fonts.major, "Aptos Display");
    assert.equal(brand.fonts.minor, "Jost*");

    assert.throws(
      () => brand.set({ colors: { custom: "#112233" } } as never),
      (error: unknown) => {
        assert(error instanceof CapabilityError);
        assert.equal(error.code, "invalid-theme");
        return true;
      },
    );

    assert.throws(() => defaultTheme.set({ name: "Mutated" }), TypeError);
  });

  it("validates color maps, format schemes, and theme overrides", () => {
    const invertedMap: ColorMap = colorMapSchema.parse({
      ...defaultColorMap,
      bg1: "dk1",
      tx1: "lt1",
      bg2: "dk2",
      tx2: "lt2",
    });
    const overrideMap: ColorMapOverride =
      colorMapOverrideSchema.parse(invertedMap);
    assert.equal(colorMapOverrideSchema.parse("master"), "master");
    assert.equal(invertedMap.tx1, "lt1");
    assert.equal(typeof overrideMap === "string", false);
    if (typeof overrideMap !== "string") {
      assert.equal(overrideMap.tx1, "lt1");
    }

    const fmt: FormatScheme = formatSchemeSchema.parse({
      name: "CustomFmt",
      bgFillStyles: [
        { kind: "solid", color: { color: "phClr" } },
        {
          kind: "gradient",
          stops: [
            { position: 0, color: { color: "phClr", tint: 0.4 } },
            { position: 1, color: { color: "phClr", shade: 0.2 } },
          ],
          path: {
            shape: "circle",
            fillToRect: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 },
          },
        },
      ],
    });
    const override: ThemeOverride = themeOverrideSchema.parse({
      colors: { accent1: "#f60" },
      fonts: { major: "Georgia" },
      formatScheme: fmt,
    });
    assert.equal(override.colors?.accent1, "#FF6600");
  });

  it("supports orthogonal majorEastAsian/minorEastAsian theme slots and eastAsianFontFamily text style", () => {
    const eaTheme = defineTheme({
      name: "Dual Script Theme",
      fonts: {
        major: "Inter",
        minor: "Aptos",
        majorEastAsian: "PingFang SC",
        minorEastAsian: "Noto Sans SC",
      },
    });
    assert.equal(eaTheme.fonts.majorEastAsian, "PingFang SC");
    assert.equal(eaTheme.fonts.minorEastAsian, "Noto Sans SC");

    // ThemeOverride can override only minorEastAsian without clobbering minor.
    const overridden = themeOverrideSchema.parse({
      fonts: { minorEastAsian: "Microsoft YaHei" },
    });
    assert.equal(overridden.fonts?.minorEastAsian, "Microsoft YaHei");

    assert.throws(
      () => defineTheme({ fonts: { majorEastAsian: "+mj-ea" } }),
      CapabilityError,
    );
    assert.throws(() =>
      themeOverrideSchema.parse({ fonts: { minorEastAsian: "minor" } }),
    );

    const parsedStyle = textStyleSchema.parse({
      fontFamily: "Inter",
      eastAsianFontFamily: "Noto Sans SC",
    });
    assert.equal(parsedStyle.eastAsianFontFamily, "Noto Sans SC");
  });
});
