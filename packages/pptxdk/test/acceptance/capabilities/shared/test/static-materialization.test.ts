import assert from "node:assert/strict";

import { deck, slide } from "@pptxdk/core/document";
import { defineTheme } from "@pptxdk/core/kernel";
import { strFromU8, unzipSync } from "fflate";
import { describe, it } from "vitest";

import { build } from "../../../test-helpers.ts";

const printBodyPr =
  '<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"/>';

describe("static writer default materialization", () => {
  it("writes the default theme line width when a line style omits it", async () => {
    const result = await build(
      deck({
        width: 960,
        height: 540,
        theme: defineTheme({
          name: "LineDefaults",
          formatScheme: { lineStyles: [{ cap: "flat" }] },
        }),
      }).append(slide({ id: "s1" })),
    );
    const themeXml = strFromU8(unzipSync(result.pptx)["ppt/theme/theme1.xml"]!);
    assert.match(themeXml, /<a:lnStyleLst><a:ln w="6350" cap="flat">/u);
  });

  it('marks a hidden slide with show="0"', async () => {
    const result = await build(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "visible" }),
        slide({ id: "hidden", hidden: true }),
      ),
    );
    const parts = unzipSync(result.pptx);
    assert.doesNotMatch(strFromU8(parts["ppt/slides/slide1.xml"]!), /show="/u);
    assert.match(
      strFromU8(parts["ppt/slides/slide2.xml"]!),
      /<p:sld [^>]*show="0"/u,
    );
  });

  it("writes explicit body defaults on print master text bodies", async () => {
    const result = await build(
      deck({
        width: 960,
        height: 540,
        notesHeaderFooter: { header: "Notes header", footer: "Notes footer" },
        handoutHeaderFooter: { footer: "Handout footer" },
      }).append(slide({ id: "s1" })),
    );
    const parts = unzipSync(result.pptx);
    const notesMaster = strFromU8(parts["ppt/notesMasters/notesMaster1.xml"]!);
    const handoutMaster = strFromU8(
      parts["ppt/handoutMasters/handoutMaster1.xml"]!,
    );
    for (const [label, xml] of [
      ["notes master", notesMaster],
      ["handout master", handoutMaster],
    ] as const) {
      assert.ok(
        xml.includes(printBodyPr),
        `Expected ${label} to write ${printBodyPr}`,
      );
      assert.doesNotMatch(xml, /<a:bodyPr\/>/u);
    }
  });
});
