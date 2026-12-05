import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import { deck, slide, slideLayout, slideMaster } from "#/document/document.ts";
import { createResolver } from "#/document/stages.ts";
import { BuildError } from "#/kernel/index.ts";

describe("masters author errors", () => {
  it("validates the writable EMU range on master and layout paragraph levels", async () => {
    const resolve = createResolver(documentCapabilities);
    const generate = createCodegen(documentCapabilities);
    for (const [field, value, valid] of [
      ["marginLeft", 0, true],
      ["marginLeft", 51_206_400 / 9525, true],
      ["marginLeft", 51_206_400.4 / 9525, true],
      ["marginLeft", 51_206_401 / 9525, false],
      ["marginLeft", -0.00001, false],
      ["marginLeft", Infinity, false],
      ["marginLeft", "20", false],
      ["indent", 0, true],
      ["indent", 51_206_400 / 9525, true],
      ["indent", -51_206_400 / 9525, true],
      ["indent", -51_206_400.4 / 9525, true],
      ["indent", -51_206_400.5 / 9525, false],
      ["indent", 51_206_400.5 / 9525, false],
      ["indent", -51_206_401 / 9525, false],
      ["indent", 51_206_401 / 9525, false],
      ["indent", NaN, false],
      ["indent", "20", false],
    ] as const) {
      const level = { [field]: value };
      const placeholders = {
        body: { type: "body", listStyles: { 1: level } },
      } as const;
      for (const owner of ["masterText", "masterSlot", "layoutSlot"] as const) {
        const master = slideMaster({
          id: "m",
          ...(owner === "masterText"
            ? { textStyles: { bodyStyle: { 1: level } } }
            : {}),
          ...(owner === "masterSlot" ? { placeholders } : {}),
        }).append(
          slideLayout({
            id: "l",
            ...(owner === "layoutSlot" ? { placeholders } : {}),
          }),
        );
        const doc = deck({ width: 960, height: 540 }).append(
          master,
          slide({ id: "s" }),
        );
        const path =
          "deck/slide-master[m]" +
          (owner === "layoutSlot" ? "/slide-layout[l]" : "");
        const prop =
          owner === "masterText"
            ? `textStyles.bodyStyle.1.${field}`
            : `placeholders.body.listStyles.1.${field}`;
        if (valid) {
          await resolve(doc);
          for (const target of ["vanilla", "react"] as const)
            generate(doc, { target });
        } else {
          await assert.rejects(resolve(doc), (error: unknown) => {
            assert(error instanceof BuildError);
            const diagnostic = error.diagnostics[0];
            assert.ok(diagnostic && "field" in diagnostic);
            assert.equal(diagnostic.path, path);
            assert.equal(diagnostic.field, prop);
            return true;
          });
          for (const target of ["vanilla", "react"] as const) {
            assert.throws(
              () => generate(doc, { target }),
              (error: unknown) => {
                assert(error instanceof CodegenError);
                assert.equal(error.diagnostics[0]?.path, `${path}@${prop}`);
                return true;
              },
            );
          }
        }
      }
    }
  });

  it("reports invalid headerFooter and footerPlaceholders with exact codegen paths", () => {
    const generate = createCodegen(documentCapabilities);

    const badHeaderFooterDoc = deck({ width: 960, height: 540 }).append(
      slideMaster({
        id: "m1",
        headerFooter: { footer: "yes" as never },
      }),
    );
    assert.throws(
      () => generate(badHeaderFooterDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide-master[m1]@headerFooter",
    );

    const badFooterPlaceholdersDoc = deck({ width: 960, height: 540 }).append(
      slideMaster({
        id: "m1",
        footerPlaceholders: { unknownSlot: {} } as never,
      }),
    );
    assert.throws(
      () => generate(badFooterPlaceholdersDoc, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide-master[m1]@footerPlaceholders",
    );
  });
});
