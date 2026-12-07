import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { describe, it } from "vitest";

import { fromFontCollection } from "#/document/document.ts";
import {
  CapabilityError,
  hasFontFaceBytes,
  isSealedFont,
  peekFontFaceResource,
} from "#/kernel/capability.ts";

import {
  buildTestTtc,
  createMinimalCffOtf,
  replaceSfntNameTable,
} from "../../../../test/sfnt-test-helpers.ts";

const jostBook = new Uint8Array(
  readFileSync(
    new URL("../../../../test/assets/fonts/Jost-400-Book.ttf", import.meta.url),
  ),
);
const jostBold = new Uint8Array(
  readFileSync(
    new URL("../../../../test/assets/fonts/Jost-700-Bold.ttf", import.meta.url),
  ),
);
const jostItalic = new Uint8Array(
  readFileSync(
    new URL(
      "../../../../test/assets/fonts/Jost-400-Italic.ttf",
      import.meta.url,
    ),
  ),
);

describe("fromFontCollection (.ttc / .otc) unpacking", () => {
  it("unpacks matching static faces from single-family and multi-family TTC/OTC containers into sealed Font values", () => {
    // Multi-family TTC: Jost* (Regular 400 + Bold 700, plus Name ID 16 Jost on Italic) + Other Family (CFF)
    const jostItalicNamed = replaceSfntNameTable(jostItalic, [
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 1,
        value: "Jost",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 2,
        value: "Italic",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 4,
        value: "Jost Italic",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 5,
        value: "1.0",
      },
      {
        platformID: 3,
        encodingID: 1,
        languageID: 0x0409,
        nameID: 16,
        value: "Jost*",
      },
    ]);
    const otherCff = createMinimalCffOtf({
      familyName: "Other CFF Family",
      weightClass: 400,
    });
    const multiTtc = buildTestTtc(
      [jostBook, jostBold, jostItalicNamed, otherCff],
      2,
    );

    const extractedJost = fromFontCollection(multiTtc, "Jost*");
    assert.equal(isSealedFont(extractedJost), true);
    assert.equal(extractedJost.family, "Jost*");
    assert.equal(extractedJost.faces?.length, 3);
    assert.deepEqual(
      extractedJost.faces?.map((f) => ({ weight: f.weight, style: f.style })),
      [
        { weight: 400, style: "normal" },
        { weight: 700, style: "normal" },
        { weight: 400, style: "italic" },
      ],
    );

    // Defensive getter isolation + zero-copy private bytes
    const firstFace = extractedJost.faces[0]!;
    assert.equal(hasFontFaceBytes(firstFace), true);
    const peeked = peekFontFaceResource(firstFace);
    assert.ok(peeked !== undefined);
    const copy1 = firstFace.data!;
    const copy2 = firstFace.data!;
    assert.notEqual(copy1, copy2);
    copy1[0] = 0xff;
    assert.notEqual(peeked.bytes[0], 0xff);

    // Single-family collection with substitute: true accepts substitute family alias
    const singleFamilyTtc = buildTestTtc([jostBook, jostBold]);
    const aliased = fromFontCollection(singleFamilyTtc, "Alias Family", {
      substitute: true,
    });
    assert.equal(aliased.family, "Alias Family");
    assert.equal(aliased.substitute, true);
    assert.equal(aliased.faces?.length, 2);

    // OTC container of CFF faces
    const otc = buildTestTtc([
      createMinimalCffOtf({ familyName: "Collection Sans", weightClass: 400 }),
      createMinimalCffOtf({
        familyName: "Collection Sans",
        weightClass: 700,
        bold: true,
      }),
    ]);
    const extractedOtc = fromFontCollection(otc, "Collection Sans");
    assert.equal(extractedOtc.faces?.length, 2);
  });

  it("rejects corrupt containers, missing families, and multi-family substitute ambiguity", () => {
    assert.throws(
      () => fromFontCollection(jostBook, "Jost*"),
      (err: unknown) =>
        err instanceof CapabilityError &&
        err.code === "unsupported-font-format",
    );
    assert.throws(
      () =>
        fromFontCollection(
          new Uint8Array([0x74, 0x74, 0x63, 0x66, 0, 1]),
          "Jost*",
        ),
      (err: unknown) =>
        err instanceof CapabilityError &&
        err.code === "unsupported-font-format",
    );

    const singleTtc = buildTestTtc([jostBook]);
    assert.throws(
      () => fromFontCollection(singleTtc, "Nonexistent Family"),
      (err: unknown) =>
        err instanceof CapabilityError && err.code === "font-family-mismatch",
    );

    const multiTtc = buildTestTtc([
      jostBook,
      createMinimalCffOtf({ familyName: "Other Sans" }),
    ]);
    assert.throws(
      () => fromFontCollection(multiTtc, "Unknown Alias", { substitute: true }),
      (err: unknown) =>
        err instanceof CapabilityError && err.code === "font-family-mismatch",
    );
  });
});
