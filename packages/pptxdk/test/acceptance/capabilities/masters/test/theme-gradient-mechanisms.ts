import assert from "node:assert/strict";

import { defineTheme, importPptx } from "@officedk/pptxdk";
import { Deck, Shape, Slide } from "@officedk/pptxdk/react";
import { deck, shape, slide } from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";

const stops = [
  { position: 0, color: { color: "phClr", tint: 0.5 } },
  { position: 1, color: { color: "phClr" } },
] as const;

const linearFill = {
  kind: "gradient" as const,
  rotWithShape: true,
  stops,
  linear: { angle: 45, scaled: true },
};

const radialFill = {
  kind: "gradient" as const,
  stops,
  path: {
    shape: "circle" as const,
    fillToRect: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 },
  },
};

const solidFill = { kind: "solid" as const, color: { color: "phClr" } };

const theme = defineTheme({
  name: "Gradient Theme",
  formatScheme: {
    name: "Gradient Format",
    fillStyles: [linearFill, radialFill, solidFill],
    bgFillStyles: [radialFill, linearFill, solidFill],
  },
});

const slideOverride = {
  formatScheme: {
    fillStyles: [radialFill, linearFill, solidFill],
  },
};

function gradientShape(id: string) {
  return {
    id,
    style: {
      position: "absolute" as const,
      left: 20,
      top: 20,
      width: 120,
      height: 80,
      background: "accent1" as const,
    },
  };
}

function assertSingleShadePerGradient(xml: string, label: string): void {
  const fills = [
    ...xml.matchAll(/<a:gradFill[^>]*>[\s\S]*?<\/a:gradFill>/gu),
  ].map((match) => match[0]);
  assert.ok(fills.length > 0, `${label} must contain gradient fills`);
  const linear = fills.filter((fill) => fill.includes("<a:lin "));
  const radial = fills.filter((fill) => fill.includes("<a:path "));
  assert.ok(linear.length > 0, `${label} must contain a linear gradient`);
  assert.ok(radial.length > 0, `${label} must contain a radial gradient`);
  for (const fill of fills) {
    const shades =
      Number(fill.includes("<a:lin ")) + Number(fill.includes("<a:path "));
    assert.equal(
      shades,
      1,
      `${label} gradient must persist exactly one EG_ShadeProperties choice: ${fill}`,
    );
  }
}

/** Theme and slide override format schemes carrying both legal gradient shade forms. */
export const themeGradientScenario: CapabilityScenario = {
  id: "mechanism-theme-format-gradient",
  capability: "masters",
  description:
    "Deck theme and slide themeOverride format fill matrices persist linear and radial gradient shadings as exclusive DrawingML choices.",
  visualCheckpoints: [
    "The slide renders a themed background shape without preview errors.",
  ],
  nativeCheckpoints: [
    "theme1.xml and the slide themeOverride part each contain linear and radial gradients with exactly one shade form per gradFill.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 320, height: 180, theme },
      createElement(
        Slide,
        { id: "gradient-slide", themeOverride: slideOverride },
        createElement(Shape, gradientShape("gradient-shape")),
      ),
    );
  },
  document() {
    return deck({ width: 320, height: 180, theme }).append(
      slide({ id: "gradient-slide", themeOverride: slideOverride }).append(
        shape(gradientShape("gradient-shape")),
      ),
    );
  },
  assert({ validation, preview }) {
    assert.deepEqual(validation.errors, []);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
  },
  async assertNative({ stage, pptx, validation }) {
    assert.deepEqual(validation.errors, [], `${stage} validation errors`);
    const parts = unzipSync(pptx);
    const themeXml = strFromU8(parts["ppt/theme/theme1.xml"]!);
    assertSingleShadePerGradient(themeXml, `${stage} theme1.xml`);
    const overridePart = validation.slides[0]?.themeOverridePart;
    assert.ok(overridePart !== undefined, `${stage} slide override part`);
    assertSingleShadePerGradient(
      strFromU8(parts[overridePart]!),
      `${stage} ${overridePart}`,
    );
    if (stage === "initial") {
      // Recover a malformed native theme that combines both shade choices into one gradFill.
      // Import isolates the extra choice, and rebuild must never write it back.
      const mixedThemeXml = themeXml.replace(
        /<a:lin [^>]*\/>/u,
        (linear) => `${linear}<a:path path="rect"/>`,
      );
      assert.notEqual(mixedThemeXml, themeXml);
      parts["ppt/theme/theme1.xml"] = new TextEncoder().encode(mixedThemeXml);
      const imported = await importPptx(zipSync(parts));
      assert.ok(
        imported.report.diagnostics.some(
          (diagnostic) =>
            diagnostic.code === "invalid-xml-value" &&
            diagnostic.attributeOrElement === "a:path",
        ),
        "mixed native gradient must report the recovered a:path choice",
      );
    }
  },
};
