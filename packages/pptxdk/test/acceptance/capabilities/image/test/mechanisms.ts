import assert from "node:assert/strict";

import { path, preset } from "@officedk/pptxdk";
import { defineSlideLayout } from "@officedk/pptxdk";
import {
  selectCapabilities,
  createImporter,
} from "@officedk/pptxdk/capabilities";
import {
  deck,
  image,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import { encodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Image } from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type { MechanismVerificationEntry } from "../../../mechanism-verification.ts";

function createTestPng(): Uint8Array {
  const png = { width: 40, height: 20, data: new Uint8Array(40 * 20 * 4) };
  for (let y = 0; y < 20; y++) {
    for (let x = 0; x < 40; x++) {
      png.data.set(
        x < 20 ? [220, 40, 40, 255] : [30, 110, 220, 255],
        (y * 40 + x) * 4,
      );
    }
  }
  return encodePng(png);
}

const samplePng = createTestPng();
const diamondCustomMask = path("M5 0 L10 5 L5 10 L0 5 Z", {
  viewBox: [10, 10],
});

export const imageRoundtripScenario: CapabilityScenario = {
  id: "mechanism-image-roundtrip",
  capability: "image",
  description:
    "Dual-author image mechanism scenario verifying embedded PNG, crop, opacity, preset & custom clipping geometries, and external/slide/home hyperlinks through full import roundtrip.",
  visualCheckpoints: [
    "Page 1 renders cropped/masked/semi-transparent/custom-clipped images with zero diagnostics.",
    "Page 2 renders target image with home action.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX retain <p:pic>, <a:srcRect>, <a:alphaModFix>, <a:prstGeom>/<a:custGeom>, and <a:hlinkClick> relationships.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "images-main" },
        createElement(Image, {
          id: "cropped-ellipse",
          name: "CroppedEllipse",
          alt: "Red and blue split sample",
          src: samplePng,
          geometry: "ellipse",
          crop: { left: 0.25, top: 0.1 },
          link: { url: "https://example.com/docs" },
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 160,
            height: 120,
            opacity: 0.75,
            border: {
              color: "#1E293B",
              width: 2,
              style: "dashed",
            },
          },
        }),
        createElement(Image, {
          id: "custom-mask-jump",
          name: "CustomMaskJump",
          src: samplePng,
          style: {
            position: "absolute",
            left: 220,
            top: 24,
            width: 140,
            height: 120,
          },
          geometry: diamondCustomMask,
          link: { id: "images-target" },
        }),
        createElement(Image, {
          id: "roundrect-home",
          name: "RoundRectHome",
          src: samplePng,
          style: {
            position: "absolute",
            left: 400,
            top: 24,
            width: 140,
            height: 120,
          },
          geometry: preset("roundRect", { adj: 20000 }),
          link: { action: "home" },
        }),
      ),
      createElement(
        Slide,
        { id: "images-target" },
        createElement(Image, {
          id: "target-img",
          name: "TargetImg",
          src: samplePng,
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 200,
            height: 100,
          },
        }),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "images-main" }).append(
        image({
          id: "cropped-ellipse",
          name: "CroppedEllipse",
          alt: "Red and blue split sample",
          src: samplePng,
          geometry: "ellipse",
          crop: { left: 0.25, top: 0.1 },
          link: { url: "https://example.com/docs" },
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 160,
            height: 120,
            opacity: 0.75,
            border: {
              color: "#1E293B",
              width: 2,
              style: "dashed",
            },
          },
        }),
        image({
          id: "custom-mask-jump",
          name: "CustomMaskJump",
          src: samplePng,
          style: {
            position: "absolute",
            left: 220,
            top: 24,
            width: 140,
            height: 120,
          },
          geometry: diamondCustomMask,
          link: { id: "images-target" },
        }),
        image({
          id: "roundrect-home",
          name: "RoundRectHome",
          src: samplePng,
          style: {
            position: "absolute",
            left: 400,
            top: 24,
            width: 140,
            height: 120,
          },
          geometry: preset("roundRect", { adj: 20000 }),
          link: { action: "home" },
        }),
      ),
      slide({ id: "images-target" }).append(
        image({
          id: "target-img",
          name: "TargetImg",
          src: samplePng,
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 200,
            height: 100,
          },
        }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.slides.length, 2);
    assert.equal(validation.slides[0]?.objects.length, 3);
  },
};

const pictureHolderLayout = defineSlideLayout({
  id: "picture-holder-layout",
  name: "Picture Holder",
  placeholders: {
    photo: {
      type: "pic",
      idx: 10,
      size: "quarter",
      style: {
        position: "absolute",
        left: 48,
        top: 48,
        width: 240,
        height: 120,
      },
      name: "Photo Slot",
    },
  },
});

export const picturePlaceholderRoundtripScenario: CapabilityScenario = {
  id: "mechanism-picture-placeholder-roundtrip",
  capability: "image",
  description:
    "Dual-author picture-placeholder mechanism scenario verifying inherited bounds without local <a:xfrm>, crop preservation, and roundtrip.",
  visualCheckpoints: [
    "Page 1 paints image inside inherited layout bounds (48, 48, 240x120) with zero diagnostics.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX retain <p:nvPr><p:ph type='pic' sz='quarter' idx='10'/></p:nvPr>, empty <p:spPr/> without <a:xfrm>, and inherited boxEmu.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "pic-master", name: "Pic Master" },
        createElement(SlideLayout, { layout: pictureHolderLayout }),
      ),
      createElement(Slide, {
        id: "pic-ph-slide",
        layout: pictureHolderLayout,
        placeholders: {
          photo: createElement(Image, {
            id: "hero-photo",
            src: samplePng,
            crop: { left: 0.1, right: 0.1 },
          }),
        },
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({ id: "pic-master", name: "Pic Master" }).append(
        slideLayout(pictureHolderLayout),
      ),
      slide({
        id: "pic-ph-slide",
        layout: pictureHolderLayout,
        placeholders: {
          photo: image({
            id: "hero-photo",
            src: samplePng,
            crop: { left: 0.1, right: 0.1 },
          }),
        },
      }),
    );
  },
  assert({ validation }) {
    assert.equal(validation.slides.length, 1);
    assert.equal(validation.slides[0]?.objects.length, 1);
  },
};

export const imageMechanismVerifications = {
  image: {
    scenario: imageRoundtripScenario,
    async assertNative({ stage, pptx, validation, openEditableDocument }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.slides.length, 2);
      const s1 = validation.slides[0]!;
      assert.equal(s1.objects.length, 3);

      const ellipse = s1.objects[0]!;
      assert.equal(ellipse.kind, "image");
      assert.equal(ellipse.name, "CroppedEllipse");
      assert.equal(ellipse.geometry, "ellipse");
      assert.deepEqual(ellipse.crop, { left: 25000, top: 10000 });
      assert.deepEqual(ellipse.link, { url: "https://example.com/docs" });
      assert.equal(ellipse.image?.contentType, "image/png");

      const customMask = s1.objects[1]!;
      assert.equal(customMask.kind, "image");
      assert.equal(customMask.geometry, "custom");
      assert.deepEqual(customMask.link, { slideId: "images-target" });

      const homeImg = s1.objects[2]!;
      assert.equal(homeImg.kind, "image");
      assert.equal(homeImg.geometry, "roundRect");
      assert.deepEqual(homeImg.link, { action: "home" });

      if (stage === "initial" && openEditableDocument !== undefined) {
        const editable = await openEditableDocument();
        const editableSlide = editable.document.children.find(
          (child) => "type" in child && child.type === "slide",
        );
        assert.ok(editableSlide !== undefined);
        const editableImages =
          "children" in editableSlide ? editableSlide.children : [];
        const hero = editableImages.find(
          (child) =>
            "props" in child && child.props["name"] === "CroppedEllipse",
        );
        assert.ok(hero !== undefined && "props" in hero);
        assert.deepEqual(
          { ...(hero.props["crop"] as Record<string, unknown>) },
          { left: 0.25, top: 0.1 },
        );
        assert.deepEqual(
          { ...(hero.props["link"] as Record<string, unknown>) },
          { url: "https://example.com/docs" },
        );

        const files = unzipSync(pptx);
        const slidePart = "ppt/slides/slide1.xml";
        files[slidePart] = strToU8(
          strFromU8(files[slidePart]!).replace(
            "<p:nvPr/></p:nvPicPr>",
            '<p:nvPr><a:videoFile r:link="rId99"/></p:nvPr></p:nvPicPr>',
          ),
        );
        const importWithoutMedia = createImporter(
          await selectCapabilities(["image"]),
        );
        const imported = await importWithoutMedia(zipSync(files));
        assert.ok(
          imported.report.diagnostics.some(
            (diagnostic) => diagnostic.code === "unsupported-mechanism",
          ),
          "media picture without a media capability must report unsupported-mechanism",
        );
      }
    },
    assertPaint({ initial, roundtrip }) {
      assert.equal(initial.pages.length, 2);
      assert.equal(roundtrip.pages.length, 2);
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.ok(roundtrip.pages[0]?.svg?.includes("<svg"));
      assert.ok(roundtrip.pages[1]?.svg?.includes("<svg"));
    },
  } satisfies MechanismVerificationEntry<
    Extract<
      import("../../../mechanism-verification.ts").ProductionMechanism,
      { readonly key: "image" }
    >
  >,
  "picture-placeholder": {
    scenario: picturePlaceholderRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.slides.length, 1);
      const pic = validation.slides[0]?.objects[0];
      assert.equal(pic?.kind, "image", `${stage} pic kind`);
      assert.deepEqual(pic?.placeholder, { type: "pic", idx: 10 });
      assert.equal(pic?.hasLocalTransform, false);
      assert.deepEqual(pic?.boxEmu, {
        x: 48 * 9525,
        y: 48 * 9525,
        width: 240 * 9525,
        height: 120 * 9525,
      });
      assert.deepEqual(pic?.crop, { left: 10000, right: 10000 });
      const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.match(slideXml, /<p:ph type="pic" sz="quarter" idx="10"\/>/u);
      assert.match(slideXml, /<p:spPr\/>/u);
    },
    assertPaint({ initial, roundtrip }) {
      for (const preview of [initial, roundtrip]) {
        assert.equal(preview.pages.length, 1);
        assert.deepEqual(preview.pages[0]?.errors, []);
        assert.ok(preview.pages[0]?.svg?.includes("<svg"));
      }
    },
  } satisfies MechanismVerificationEntry<
    Extract<
      import("../../../mechanism-verification.ts").ProductionMechanism,
      { readonly key: "picture-placeholder" }
    >
  >,
} as const;
