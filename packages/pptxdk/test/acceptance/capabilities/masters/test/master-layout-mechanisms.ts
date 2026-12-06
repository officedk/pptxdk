import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { defineSlideLayout, font } from "@officedk/pptxdk";
import {
  deck,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type {
  CapabilityScenario,
  NativeRoundtripAssertContext,
} from "../../../acceptance-runner.ts";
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

const primaryCoverLayout = defineSlideLayout({
  id: "cover",
  name: "Cover Layout",
  type: "title",
  preserve: true,
});

const primaryIdleLayout = defineSlideLayout({
  id: "custom-idle",
  name: "Custom Idle",
  matchingName: "Custom Idle",
  userDrawn: true,
  preserve: true,
  showMasterShapes: false,
  showMasterPlaceholderAnimations: false,
});

const secondaryIdleLayout = defineSlideLayout({
  id: "secondary-blank",
  name: "Secondary Blank",
  type: "blank",
  preserve: true,
});

/**
 * Dual-author scenario verifying multiple SlideMasters, used and idle SlideLayouts,
 * preserve flags, and slide-to-layout/master relationship binding across roundtrip.
 */
export const masterLayoutOwnershipScenario: CapabilityScenario = {
  id: "mechanism-master-layout-ownership",
  capability: "masters",
  description:
    "Multi-master deck with explicit SlideMasters, used and idle SlideLayouts, preserve semantics, and slide-to-layout relationship binding.",
  visualCheckpoints: [
    "Slide 1 renders cleanly against explicit multi-master layout ownership.",
  ],
  nativeCheckpoints: [
    "Both masters, all 3 layouts (including 2 idle), preserve settings, and slide-to-layout relationship survive initial emit and import roundtrip.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "brand-a", name: "Brand A Master", preserve: true },
        createElement(SlideLayout, { layout: primaryCoverLayout }),
        createElement(SlideLayout, { layout: primaryIdleLayout }),
      ),
      createElement(
        SlideMaster,
        { id: "brand-b", name: "Brand B Master" },
        createElement(SlideLayout, { layout: secondaryIdleLayout }),
      ),
      createElement(
        Slide,
        { id: "cover-slide", layout: primaryCoverLayout },
        createElement(
          Text,
          {
            id: "heading",
            name: "Heading",
            style: {
              position: "absolute",
              left: 32,
              top: 28,
              width: 320,
              height: 48,
              fontFamily: jostFont,
              fontSize: "24pt",
              color: "#0F172A",
            },
          },
          "Master Owned Slide",
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "brand-a",
        name: "Brand A Master",
        preserve: true,
      }).append(
        slideLayout(primaryCoverLayout),
        slideLayout(primaryIdleLayout),
      ),
      slideMaster({ id: "brand-b", name: "Brand B Master" }).append(
        slideLayout(secondaryIdleLayout),
      ),
      slide({ id: "cover-slide", layout: primaryCoverLayout }).append(
        text("Master Owned Slide", {
          id: "heading",
          name: "Heading",
          style: {
            position: "absolute",
            left: 32,
            top: 28,
            width: 320,
            height: 48,
            fontFamily: jostFont,
            fontSize: "24pt",
            color: "#0F172A",
          },
        }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.masters?.length, 2);
    assert.equal(validation.masters?.[0]?.layouts.length, 2);
    assert.equal(validation.masters?.[1]?.layouts.length, 1);
    assert.equal(validation.slides.length, 1);
    assert.equal(
      validation.slides[0]?.layoutPart,
      validation.masters?.[0]?.layouts[0]?.part,
    );
  },
};

const assertMasterLayoutNative = ({
  stage,
  validation,
}: NativeRoundtripAssertContext): void => {
  assert.equal(validation.errors.length, 0, `${stage} validation errors`);
  assert.equal(validation.masters?.length, 2, `${stage} master count`);
  const [m1, m2] = validation.masters;
  assert.equal(m1?.name, "Brand A Master");
  assert.equal(m1?.preserve, true);
  assert.equal(m1?.layouts.length, 2);
  assert.equal(m1?.layouts[0]?.name, "Cover Layout");
  assert.equal(m1?.layouts[0]?.type, "title");
  assert.equal(m1?.layouts[0]?.preserve, true);
  assert.equal(m1?.layouts[1]?.name, "Custom Idle");
  assert.equal(m1?.layouts[1]?.matchingName, "Custom Idle");
  assert.equal(m1?.layouts[1]?.userDrawn, true);
  assert.equal(m1?.layouts[1]?.preserve, true);
  assert.equal(m1?.layouts[1]?.showMasterShapes, false);
  assert.equal(m1?.layouts[1]?.showMasterPlaceholderAnimations, false);

  assert.equal(m2?.name, "Brand B Master");
  assert.equal(m2?.preserve, undefined);
  assert.equal(m2?.layouts.length, 1);
  assert.equal(m2?.layouts[0]?.name, "Secondary Blank");
  assert.equal(m2?.layouts[0]?.type, "blank");
  assert.equal(m2?.layouts[0]?.preserve, true);

  const allIds = [
    m1.id,
    m2.id,
    ...m1.layouts.map((l) => l.id),
    ...m2.layouts.map((l) => l.id),
  ];
  assert.equal(new Set(allIds).size, 5);
  for (const id of allIds) {
    assert.ok(id >= 2_147_483_648);
  }
  assert.equal(validation.slides.length, 1);
  assert.equal(validation.slides[0]?.layoutPart, m1?.layouts[0]?.part);
  assert.equal(validation.slides[0]?.masterPart, m1?.part);
};

export const masterOwnershipVerifications: Pick<
  ExhaustiveMechanismVerificationMap,
  "slide-master" | "slide-layout"
> = {
  "slide-master": {
    scenario: masterLayoutOwnershipScenario,
    assertNative: assertMasterLayoutNative,
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 1);
      // Pure-file roundtrip uses unembedded Jost*; static preview reports preview-missing-font.
      assert.ok(
        roundtrip.pages[0]?.errors.some(
          (err) => err.code === "preview-missing-font",
        ),
        "Pure-file roundtrip without embedded font must report preview-missing-font",
      );
    },
  },
  "slide-layout": {
    scenario: masterLayoutOwnershipScenario,
    assertNative: assertMasterLayoutNative,
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 1);
      assert.ok(
        roundtrip.pages[0]?.errors.some(
          (err) => err.code === "preview-missing-font",
        ),
        "Pure-file roundtrip without embedded font must report preview-missing-font",
      );
    },
  },
};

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

/**
 * Contrasts a slide title inheriting the layout 32pt size with a sibling slide declaring an equal
 * explicit 32pt override, so local and inherited equal values stay distinguishable after roundtrip.
 */
export const layoutInheritanceOverrideScenario: CapabilityScenario = {
  id: "masters-layout-inheritance-vs-equal-override",
  capability: "masters",
  description:
    "Dual-author scenario contrasting a slide title inheriting layout 32pt fontSize with a sibling slide explicitly declaring an equal 32pt override.",
  visualCheckpoints: [
    "Page 1 renders layout-inherited 32pt title; Page 2 renders locally overridden equal-value 32pt crimson title.",
  ],
  nativeCheckpoints: [
    "Slide 1 omits local sz while slide 2 emits sz='3200'; the imported layout keeps 32pt and slide 1 keeps no local size declaration.",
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
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 2);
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
  },
};
