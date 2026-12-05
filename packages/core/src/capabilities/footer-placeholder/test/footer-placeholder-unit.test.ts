import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { printHeaderFooterSchema } from "#/capabilities/footer-placeholder/print-header-footer.ts";
import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import { deck, slide } from "#/document/document.ts";

describe("footer-placeholder author schema invariants", () => {
  it("validates BCP 47 lang on PrintDateTimeValue objects", () => {
    assert.equal(
      printHeaderFooterSchema.safeParse({
        dateTime: { format: "datetime1", lang: "en-US" },
      }).success,
      true,
    );
    assert.equal(
      printHeaderFooterSchema.safeParse({
        dateTime: { format: "datetime1", lang: "not a valid lang!" },
      }).success,
      false,
    );
  });

  it("reports invalid print date language as an unexpressible codegen value", () => {
    const generate = createCodegen(documentCapabilities);
    const invalidLangDeck = deck({
      notesHeaderFooter: {
        dateTime: { format: "datetime1", lang: "bad lang!" },
      },
    }).append(slide({ id: "s1" }));
    assert.throws(
      () => generate(invalidLangDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value",
    );
  });
});
