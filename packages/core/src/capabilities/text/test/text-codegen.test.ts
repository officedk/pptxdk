import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  cell,
  dateTime,
  deck,
  notes,
  paragraph,
  row,
  shape,
  slide,
  span,
  table,
  text,
} from "#/document/document.ts";
import { createResolver } from "#/document/stages.ts";
import { CommonContainer } from "#/kernel/document.ts";
import { BuildError } from "#/kernel/index.ts";

describe("text capability author errors", () => {
  it("validates paragraph and run style fields at the author node in resolve and both codegen targets", async () => {
    const resolve = createResolver(documentCapabilities);
    const generate = createCodegen(documentCapabilities);
    for (const [style, field] of [
      [{ marginLeft: -0.00001 }, "marginLeft"],
      [{ marginLeft: 51_206_401 / 9525 }, "marginLeft"],
      [{ marginLeft: 10_600 }, "marginLeft"],
      [{ indent: -51_206_400.5 / 9525 }, "indent"],
      [{ indent: 51_206_400.5 / 9525 }, "indent"],
      [{ indent: -51_206_401 / 9525 }, "indent"],
      [{ indent: 51_206_401 / 9525 }, "indent"],
      [{ marginLeft: Infinity }, "marginLeft"],
      [{ indent: NaN }, "indent"],
      [{ marginLeft: "20" }, "marginLeft"],
      [{ indent: "20" }, "indent"],
      [{ list: { type: "bullet", character: "\u0000" } }, "list.character"],
      [{ baselineShift: "0%" }, "baselineShift"],
    ] as const) {
      const isRun = field === "baselineShift";
      const p = isRun
        ? paragraph(span("item", { id: "run", style: style }), {
            id: "p",
          })
        : paragraph("item", { id: "p", style: style as never });
      const doc = deck({ width: 960, height: 540 }).append(
        slide({ id: "s" }).append(
          text([p], { id: "t", style: { width: 200, height: 50 } }),
        ),
      );
      const path =
        "deck/slide[s]/text[t]/paragraph[p]" + (isRun ? "/span[run]" : "");
      await assert.rejects(resolve(doc), (error: unknown) => {
        assert(error instanceof BuildError);
        const diagnostic = error.diagnostics[0];
        assert.ok(diagnostic && "field" in diagnostic);
        assert.equal(diagnostic.path, path);
        assert.equal(diagnostic.field, `style.${field}`);
        return true;
      });
      for (const target of ["react", "vanilla"] as const) {
        assert.throws(
          () => generate(doc, { target }),
          (error: unknown) => {
            assert(error instanceof CodegenError);
            assert.equal(error.diagnostics[0]?.path, `${path}@style.${field}`);
            return true;
          },
        );
      }
    }
  });

  it("locates invalid paragraph geometry inside shapes, table cells, and notes", async () => {
    const resolve = createResolver(documentCapabilities);
    const invalid = () =>
      paragraph("item", { id: "p", style: { indent: Infinity } });
    for (const [host, hostPath] of [
      [
        shape([invalid()], { id: "shape", style: { width: 200, height: 50 } }),
        "shape[shape]",
      ],
      [
        table({ id: "table", columns: [200] }).append(
          row({ id: "r" }).append(cell([invalid()], { id: "c" })),
        ),
        "table[table]/row[r]/cell[c]",
      ],
      [notes([invalid()]), "notes[1]"],
    ] as const) {
      const doc = deck({ width: 960, height: 540 }).append(
        slide({ id: "s" }).append(host),
      );
      await assert.rejects(resolve(doc), (error: unknown) => {
        assert(error instanceof BuildError);
        const diagnostic = error.diagnostics[0];
        assert.ok(diagnostic && "field" in diagnostic);
        assert.equal(diagnostic.path, `deck/slide[s]/${hostPath}/paragraph[p]`);
        assert.equal(diagnostic.field, "style.indent");
        return true;
      });
    }
  });

  it("rejects invalid rich-text children, unsupported props, and date formats with exact codegen paths", () => {
    const generate = createCodegen(documentCapabilities);

    const badSlideNum = new CommonContainer("slide-number", "slide-number", {
      id: "sn1",
      // @ts-expect-error Exercise invalid placement supplied at runtime.
    }).append(paragraph("illegal"));
    const badSlideNumDeck = deck().append(
      slide({ id: "s1" }).append(
        text([paragraph([badSlideNum])], {
          id: "t1",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 100,
            height: 40,
          },
        }),
      ),
    );
    assert.throws(
      () => generate(badSlideNumDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[1]/slide-number[sn1]",
    );

    const nestedParagraphDeck = deck().append(
      slide({ id: "s1" }).append(
        text(
          // @ts-expect-error Exercise invalid placement supplied at runtime.
          [paragraph([paragraph("nested", { id: "inner" })], { id: "outer" })],
          {
            id: "t1",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 100,
              height: 40,
            },
          },
        ),
      ),
    );
    assert.throws(
      () => generate(nestedParagraphDeck, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[outer]/paragraph[inner]",
    );

    const badSpanPropDeck = deck().append(
      slide({ id: "s1" }).append(
        text(
          [
            paragraph([
              span("x", { id: "sp1", align: "left" } as unknown as Record<
                string,
                unknown
              >),
            ]),
          ],
          {
            id: "t1",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 100,
              height: 40,
            },
          },
        ),
      ),
    );
    assert.throws(
      () => generate(badSpanPropDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[1]/span[sp1]@align",
    );

    const badDateTimeFormatDeck = deck().append(
      slide({ id: "s1" }).append(
        text(
          [
            paragraph([
              dateTime({
                id: "dt1",
                format: "invalid-format" as never,
              }),
            ]),
          ],
          {
            id: "t1",
            style: { width: 100, height: 40 },
          },
        ),
      ),
    );
    assert.throws(
      () => generate(badDateTimeFormatDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/text[t1]/paragraph[1]/date-time[dt1]@format",
    );
  });
});
