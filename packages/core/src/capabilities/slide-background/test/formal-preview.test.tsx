import assert from "node:assert/strict";

import { validatePptx } from "@pptxdk/validation";
import { PNG } from "pngjs";
import { createElement } from "react";
import { describe, it } from "vitest";

import { motionCapability } from "#/capabilities/motion/motion.ts";
import { notesCapability } from "#/capabilities/notes/notes.ts";
import { linearGradient, shapeCapability } from "#/capabilities/shape/shape.ts";
import {
  transitionCapability,
  transitions,
} from "#/capabilities/transition/transition.ts";
import { documentCapabilities } from "#/document/all.ts";
import { deck, notes, shape, slide } from "#/document/document.ts";
import { slideBackgroundCapability } from "#/document/index.ts";
import type { CapabilityModule, CommonNode } from "#/kernel/index.ts";

import { Shape } from "../../../../test/adapters.ts";
import { paintSync as paint } from "../../../../test/adapters.ts";
import { Deck, Slide, expandDocument } from "../../../../test/adapters.ts";
import { createResolver } from "../../../../test/sync-stages.ts";
import { emit } from "../../../../test/sync-stages.ts";

function runDocPreview(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (document: CommonNode) => {
    const resolution = resolveWith(document);
    return {
      ...emit(resolution),
      ...paint(resolution),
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

      const blankPage = result.pages[0]!;
      assert.equal(blankPage.id, "blank");
      assert.equal(blankPage.page, 1);
      assert.deepEqual(blankPage.errors, []);
      assert.ok(blankPage.png !== undefined);
      const blankPng = PNG.sync.read(Buffer.from(blankPage.png));
      assert.equal(blankPng.width, 320);
      assert.equal(blankPng.height, 180);
      assert.deepEqual([...blankPng.data.subarray(0, 4)], [255, 255, 255, 255]);

      const solidPage = result.pages[1]!;
      assert.equal(solidPage.id, "solid");
      assert.equal(solidPage.page, 2);
      assert.deepEqual(solidPage.errors, []);
      assert.ok(solidPage.png !== undefined);
      const solidPng = PNG.sync.read(Buffer.from(solidPage.png));
      assert.deepEqual(
        [...solidPng.data.subarray(0, 4)],
        [0x12, 0x34, 0x56, 255],
      );
    }
  });

  it("renders linear-gradient background and rejects corrupt image background with located error while keeping valid pages and PPTX", async () => {
    const previewDoc = runDocPreview(documentCapabilities);
    const validPng = new PNG({ width: 2, height: 2 });
    validPng.data.fill(255);
    const corruptPng = new Uint8Array(PNG.sync.write(validPng));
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
    assert.ok(result.pages[0]?.png !== undefined);
    assert.match(result.pages[0]?.svg ?? "", /<linearGradient/u);

    assert.equal(result.pages[1]?.png, undefined);
    assert.equal(result.pages[1]?.errors.length, 1);
    assert.equal(result.pages[1]?.errors[0]?.code, "preview-corrupt-image");
    assert.equal(
      result.pages[1]?.errors[0]?.path,
      "deck/slide[corrupt]/background",
    );
    assert.ok(result.pages[2]?.png !== undefined);
  });
});
