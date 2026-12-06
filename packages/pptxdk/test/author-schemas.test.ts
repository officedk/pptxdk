import assert from "node:assert/strict";

import {
  BuildError,
  authorIdSchema,
  layoutLengthSchema,
  layoutSpacingSchema,
  layoutStyleSchema,
  linkTargetSchema,
  paddingStyleSchema,
  placeholderSizeSchema,
  resolve,
  type AuthorId,
  type LayoutLength,
  type LayoutSpacing,
  type LayoutStyle,
  type LinkTarget,
  type PaddingStyle,
  type PlaceholderSize,
} from "@officedk/pptxdk";
import { box, deck, group, shape, slide, text } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

describe("Slice 1: core author primitives & layout schemas", () => {
  it("validates AuthorId via authorIdSchema and rejects invalid ids through resolve with localized BuildError", async () => {
    const validId: AuthorId = authorIdSchema.parse("hero-title");
    assert.equal(validId, "hero-title");

    for (const invalid of ["", "   ", 123, null, {}]) {
      assert.equal(authorIdSchema.safeParse(invalid).success, false);
      await assert.rejects(
        resolve(
          deck({ width: 320, height: 180 }).append(
            slide({ id: "s1" }).append(
              text("Invalid id", { id: invalid as never }),
            ),
          ),
        ),
        (error: unknown) => {
          assert(error instanceof BuildError);
          assert.equal(error.diagnostics[0]?.code, "invalid-prop");
          assert.equal(error.diagnostics[0]?.path, "deck/slide[s1]/text[1]");
          return true;
        },
      );
    }
  });

  it("validates LayoutLength and LayoutSpacing including percentages, tuples, and auto", () => {
    const validLengths: readonly LayoutLength[] = [
      0,
      120,
      -20,
      "50%",
      ".5%",
      "-12.5%",
      "auto",
    ];
    for (const value of validLengths) {
      assert.equal(layoutLengthSchema.parse(value), value);
    }

    for (const invalid of [
      Number.NaN,
      Number.POSITIVE_INFINITY,
      "20px",
      "20pt",
      "",
      "%",
      null,
    ]) {
      assert.equal(layoutLengthSchema.safeParse(invalid).success, false);
    }

    const validSpacings: readonly LayoutSpacing[] = [
      12,
      [10, 20],
      [1, 2, 3, 4],
      [-4, 8],
    ];
    for (const value of validSpacings) {
      assert.deepEqual(layoutSpacingSchema.parse(value), value);
    }

    for (const invalid of [
      [10],
      [1, 2, 3],
      [1, 2, 3, 4, 5],
      ["10", 20],
      Number.NaN,
    ]) {
      assert.equal(layoutSpacingSchema.safeParse(invalid).success, false);
    }
  });

  it("validates PaddingStyle and Block/Flex/Grid LayoutStyle via Zod schemas", async () => {
    const pad: PaddingStyle = paddingStyleSchema.parse({
      padding: [8, 16],
      paddingTop: 12,
    });
    assert.deepEqual(pad, { padding: [8, 16], paddingTop: 12 });
    assert.equal(paddingStyleSchema.safeParse({ padding: -1 }).success, false);
    assert.equal(
      paddingStyleSchema.safeParse({ paddingLeft: -2 }).success,
      false,
    );
    assert.equal(paddingStyleSchema.safeParse({ margin: 10 }).success, false);

    const flexLayout: LayoutStyle = layoutStyleSchema.parse({
      display: "flex",
      flexDirection: "column",
      justifyContent: "space-between",
      alignItems: "center",
      gap: 12,
      width: "100%",
      height: "auto",
      padding: [8, 12, 16, 20],
      zIndex: 2,
    });
    assert.equal(flexLayout.display, "flex");

    const gridLayout: LayoutStyle = layoutStyleSchema.parse({
      display: "grid",
      gridTemplateColumns: "120px 1fr auto",
      gridTemplateRows: "auto",
      gridAutoRows: "40px",
      gridColumn: "1 / span 2",
      gridRow: 2,
      justifyItems: "stretch",
      justifySelf: "center",
    });
    assert.equal(gridLayout.gridColumn, "1 / span 2");

    assert.equal(
      layoutStyleSchema.safeParse({ display: "inline" }).success,
      false,
    );
    assert.equal(
      layoutStyleSchema.safeParse({ aspectRatio: 0 }).success,
      false,
    );
    assert.equal(
      layoutStyleSchema.safeParse({ flexShrink: -1 }).success,
      false,
    );
    assert.equal(
      layoutStyleSchema.safeParse({ unknownLayoutProp: 1 }).success,
      false,
    );

    for (const size of ["full", "half", "quarter"] as const) {
      const parsed: PlaceholderSize = placeholderSizeSchema.parse(size);
      assert.equal(parsed, size);
    }
    assert.equal(placeholderSizeSchema.safeParse("third").success, false);

    // Visual placeholder styling is validated by the same public resolve path that shapes use.
    const styled = box({
      id: "styled",
      style: {
        position: "absolute",
        left: 60,
        top: 100,
        width: 480,
        height: 320,
        background: "#FFFFFF",
        border: { color: "#112233", width: 1, style: "solid" },
        boxShadow: "none",
        flipH: true,
        flipV: false,
      },
    });
    const resolution = await resolve(
      deck({ width: 640, height: 480 }).append(
        slide({ id: "s1" }).append(styled),
      ),
    );
    assert.equal(resolution.slide("s1").get("styled").box?.width, 480);
  });

  it("validates LinkTarget via linkTargetSchema and resolve diagnostics", async () => {
    const idTarget: LinkTarget = linkTargetSchema.parse({ id: "details" });
    const urlTarget: LinkTarget = linkTargetSchema.parse({
      url: "https://example.test",
    });
    const homeTarget: LinkTarget = linkTargetSchema.parse({ action: "home" });
    assert.deepEqual(idTarget, { id: "details" });
    assert.deepEqual(urlTarget, { url: "https://example.test" });
    assert.deepEqual(homeTarget, { action: "home" });

    for (const invalid of [
      "not-an-object",
      null,
      {},
      { id: undefined },
      { id: "a", url: "https://x.test" },
      { action: "next" },
      { unknown: "value" },
    ]) {
      await assert.rejects(
        resolve(
          deck({ width: 320, height: 180 }).append(
            slide({ id: "s1" }).append(
              box({ id: "cta", link: invalid as never }),
            ),
          ),
        ),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics[0]?.path === "deck/slide[s1]/box[cta]" &&
          error.diagnostics[0]?.message.includes("link"),
      );
    }
  });

  it("resolves percentage, pixel, inset, and auto-sized containers without exposing internal contracts", async () => {
    for (const style of [
      { width: "100%", height: "auto" },
      { position: "relative", width: 240, height: 120 },
      { position: "absolute", inset: 24 },
    ] as const) {
      const resolution = await resolve(
        deck({ width: 640, height: 360 }).append(
          slide({ id: "s1" }).append(box({ id: "b", style })),
        ),
      );
      assert.equal(resolution.slide("s1").get("b").id, "b");
    }

    const autoGroup = group({ id: "g", style: { width: "auto" } }).append(
      shape({ id: "child", style: { width: 40, height: 20 } }),
    );
    const resolution = await resolve(
      deck({ width: 640, height: 360 }).append(
        slide({ id: "s1" }).append(autoGroup),
      ),
    );
    assert.equal(resolution.slide("s1").get("g").id, "g");
  });
});
