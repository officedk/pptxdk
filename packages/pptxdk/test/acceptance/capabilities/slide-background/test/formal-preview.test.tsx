import assert from "node:assert/strict";

import { paintPng } from "@officedk/pptxdk/node";
import { documentCapabilities } from "@pptxdk/core";
import { slideBackgroundCapability } from "@pptxdk/core";
import { motionCapability } from "@pptxdk/core/capabilities/motion";
import { notesCapability } from "@pptxdk/core/capabilities/notes";
import {
  linearGradient,
  shapeCapability,
} from "@pptxdk/core/capabilities/shape";
import {
  transitionCapability,
  transitions,
} from "@pptxdk/core/capabilities/transition";
import { deck, notes, shape, slide } from "@pptxdk/core/document";
import type { CapabilityModule, CommonNode } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { decodePng, encodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { createElement } from "react";
import { describe, it } from "vitest";

import { Shape } from "../../../adapters.ts";
import { paint } from "../../../adapters.ts";
import { Deck, Slide, expandDocument } from "../../../adapters.ts";

function runDocPreview(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (document: CommonNode) => {
    const resolution = await resolveWith(document);
    return {
      resolution,
      ...(await emit(resolution)),
      ...(await paint(resolution)),
    };
  };
}

describe("Slice 1: core bound slide preview & slideBackgroundCapability", () => {
  it("renders default white and solid backgrounds across both authoring entries using bound slide role", async () => {
    const previewDoc = runDocPreview([
      slideBackgroundCapability,
      shapeCapability,
      notesCapability,
      transitionCapability,
      motionCapability,
    ]);

    const jsxRoot = await expandDocument(
      createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(Slide, { id: "blank" }),
        createElement(
          Slide,
          {
            id: "solid",
            background: "#123456",
            transition: transitions.fade(),
          },
          createElement(Shape, {
            id: "dummy-ignored-for-bg-check",
            style: {
              position: "absolute",
              left: 0,
              top: 0,
              width: 10,
              height: 10,
            },
          }),
        ),
      ),
    );
    const pureJsx = await expandDocument(
      createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(Slide, { id: "blank" }),
        createElement(Slide, {
          id: "solid",
          background: "#123456",
          transition: transitions.fade(),
        }),
      ),
    );
    void jsxRoot;

    const impDoc = deck({ width: 320, height: 180 }).append(
      slide({ id: "blank" }),
      slide({
        id: "solid",
        background: "#123456",
        transition: transitions.fade(),
      }).append(notes("Speaker note stays off canvas")),
    );
    void shape;

    for (const [label, doc] of [
      ["jsx", pureJsx],
      ["document", impDoc],
    ] as const) {
      const result = await previewDoc(doc);
      assert.equal(result.pages.length, 2, label);
      const validation = await validatePptx(result.pptx);
      assert.deepEqual(validation.errors, [], label);

      const pngResult = await paintPng(result.resolution);

      const blankPage = result.pages[0]!;
      assert.equal(blankPage.id, "blank");
      assert.equal(blankPage.page, 1);
      assert.deepEqual(blankPage.errors, []);
      assert.ok(blankPage.svg?.includes("<svg"));
      const blankPng = decodePng(pngResult.pages[0]!.png!);
      assert.equal(blankPng.width, 320);
      assert.equal(blankPng.height, 180);
      assert.deepEqual([...blankPng.data.subarray(0, 4)], [255, 255, 255, 255]);

      const solidPage = result.pages[1]!;
      assert.equal(solidPage.id, "solid");
      assert.equal(solidPage.page, 2);
      assert.deepEqual(solidPage.errors, []);
      assert.ok(solidPage.svg?.includes("#123456"));
      const solidPng = decodePng(pngResult.pages[1]!.png!);
      assert.deepEqual(
        [...solidPng.data.subarray(0, 4)],
        [0x12, 0x34, 0x56, 255],
      );
    }
  });

  it("renders linear-gradient background and rejects corrupt image background with located error while keeping valid pages and PPTX", async () => {
    const previewDoc = runDocPreview(documentCapabilities);
    const validPng = { width: 2, height: 2, data: new Uint8Array(2 * 2 * 4) };
    validPng.data.fill(255);
    const corruptPng = encodePng(validPng);
    const idat = Buffer.from(corruptPng).indexOf(Buffer.from("IDAT"));
    corruptPng[idat + 6] = (corruptPng[idat + 6] ?? 0) ^ 0xff;
    corruptPng[idat + 7] = (corruptPng[idat + 7] ?? 0) ^ 0xff;

    const doc = deck({ width: 320, height: 180 }).append(
      slide({
        id: "grad",
        background: linearGradient(90, "#112233", "#445566"),
      }),
      slide({ id: "corrupt", background: { image: corruptPng } }),
      slide({ id: "ok", background: "#ABCDEF" }),
    );
    const result = await previewDoc(doc);
    const validation = await validatePptx(result.pptx);
    assert.deepEqual(validation.errors, []);
    assert.deepEqual(result.pages[0]?.errors, []);
    assert.match(result.pages[0]?.svg ?? "", /<linearGradient/u);

    assert.equal(result.pages[1]?.svg, undefined);
    assert.equal(result.pages[1]?.errors.length, 1);
    assert.equal(result.pages[1]?.errors[0]?.code, "preview-corrupt-image");
    assert.equal(
      result.pages[1]?.errors[0]?.path,
      "deck/slide[corrupt]/background",
    );
    assert.ok(result.pages[2]?.svg?.includes("#ABCDEF"));
  });
});
