import assert from "node:assert/strict";

import { resolve } from "@officedk/pptxdk";
import { defineSlideLayout } from "@officedk/pptxdk";
import { BuildError } from "@officedk/pptxdk";
import {
  placeholder,
  deck,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strToU8, zipSync } from "fflate";
import { createElement } from "react";
import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Deck,
  Slide,
  SlideLayout,
  SlideMaster,
  expandDocument,
} from "../../../adapters.ts";
import { placeholderAuthorValueScenario } from "./author-value-scenario.ts";
import { contentPlaceholderRoundtripScenario } from "./mechanisms.ts";

const resolveDocument = resolve;

describe("Placeholder capability acceptance & isolation", () => {
  it("runs unpopulated content placeholder dual-author scenarios through shared runner", async () => {
    for (const scenario of [
      contentPlaceholderRoundtripScenario,
      placeholderAuthorValueScenario,
    ]) {
      const execution = await runCapabilityScenario(scenario);
      assert.equal(execution.runs.length, 2);
      assert.deepEqual(
        execution.runs.map((run) => run.author),
        ["jsx", "document"],
      );
      assert.deepEqual(execution.roundtrip.importReport.diagnostics, []);
    }
  });

  it("rejects invalid placeholder declarations at resolve time", async () => {
    const validLayout = defineSlideLayout({
      id: "reject-layout",
      name: "Reject Layout",
      type: "obj",
      placeholders: {
        content: {
          type: "obj",
          idx: 1,
          style: {
            position: "absolute",
            left: 40,
            top: 80,
            width: 240,
            height: 180,
          },
        },
      },
    });

    await assert.rejects(
      async () =>
        resolveDocument(
          deck().append(
            slide({ id: "missing-binding" }).append(placeholder({})),
          ),
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "broken-reference"),
    );

    await assert.rejects(
      async () =>
        resolveDocument(
          deck().append(
            slideMaster({ id: "m-rej" }).append(slideLayout(validLayout)),
            slide({ id: "unknown-prop", layout: validLayout }).append(
              placeholder({
                placeholder: "content",
                bogus: 1,
              } as never),
            ),
          ),
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "unknown-prop"),
    );

    const badChildDoc = await expandDocument(
      createElement(
        Deck,
        null,
        createElement(
          SlideMaster,
          { id: "m-rej" },
          createElement(SlideLayout, { layout: validLayout }),
        ),
        createElement(
          Slide,
          { id: "with-child", layout: validLayout },
          createElement(
            "placeholder" as never,
            { placeholder: "content" },
            createElement("shape" as never, {
              style: {
                position: "absolute",
                left: 0,
                top: 0,
                width: 20,
                height: 20,
              },
            }),
          ),
        ),
      ),
    );
    await assert.rejects(
      async () => resolveDocument(badChildDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "invalid-structure"),
    );

    for (const invalidMasterRole of [
      "obj",
      "ctrTitle",
      "subTitle",
      "content",
      "pic",
      "chart",
      "tbl",
      "clipArt",
      "dgm",
      "media",
    ] as const) {
      await assert.rejects(
        async () =>
          resolveDocument(
            deck().append(
              slideMaster({
                id: "m-bad-role",
                placeholders: {
                  bad: { type: invalidMasterRole as never },
                },
              }).append(slideLayout(validLayout)),
              slide({ id: "s1", layout: validLayout }),
            ),
          ),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (diag) =>
              diag.code === "invalid-prop" &&
              diag.path === "deck/slide-master[m-bad-role]" &&
              "field" in diag &&
              diag.field === "placeholders.bad.type",
          ),
        `vanilla SlideMaster must reject non-master role ${invalidMasterRole}`,
      );

      const badMasterJsx = await expandDocument(
        createElement(
          Deck,
          null,
          createElement(
            SlideMaster,
            {
              id: "m-bad-role-jsx",
              placeholders: {
                bad: { type: invalidMasterRole as never },
              },
            },
            createElement(SlideLayout, { layout: validLayout }),
          ),
          createElement(Slide, { id: "s1", layout: validLayout }),
        ),
      );
      await assert.rejects(
        async () => resolveDocument(badMasterJsx),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (diag) =>
              diag.code === "invalid-prop" &&
              diag.path === "deck/slide-master[m-bad-role-jsx]" &&
              "field" in diag &&
              diag.field === "placeholders.bad.type",
          ),
        `JSX SlideMaster must reject non-master role ${invalidMasterRole}`,
      );
    }
  });

  it("validates slideMaster placeholder roles offline via validatePptx", async () => {
    const aNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const rNs =
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const pNs = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const relNs =
      "http://schemas.openxmlformats.org/package/2006/relationships";
    const ctNs = "http://schemas.openxmlformats.org/package/2006/content-types";

    const placeholderShape = (id: number, name: string, phXml: string) =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;

    const validMasterPlaceholders = [
      placeholderShape(2, "Title", '<p:ph type="title"/>'),
      placeholderShape(3, "Body", '<p:ph type="body" idx="1"/>'),
      placeholderShape(4, "Date", '<p:ph type="dt" sz="half" idx="2"/>'),
      placeholderShape(5, "Footer", '<p:ph type="ftr" sz="quarter" idx="3"/>'),
      placeholderShape(
        6,
        "Slide Number",
        '<p:ph type="sldNum" sz="quarter" idx="4"/>',
      ),
      placeholderShape(7, "Header", '<p:ph type="hdr" sz="quarter" idx="5"/>'),
    ].join("");

    const makeArchive = (masterPhShapesXml: string) =>
      zipSync({
        "[Content_Types].xml": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${ctNs}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`,
        ),
        "_rels/.rels": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}"><Relationship Id="rId1" Type="${rNs}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
        ),
        "ppt/presentation.xml": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="${aNs}" xmlns:r="${rNs}" xmlns:p="${pNs}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
        ),
        "ppt/_rels/presentation.xml.rels": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}"><Relationship Id="rId1" Type="${rNs}/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="${rNs}/slide" Target="slides/slide1.xml"/></Relationships>`,
        ),
        "ppt/theme/theme1.xml": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="${aNs}" name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2><a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="10B981"/></a:accent2><a:accent3><a:srgbClr val="F59E0B"/></a:accent3><a:accent4><a:srgbClr val="EF4444"/></a:accent4><a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="06B6D4"/></a:accent6><a:hlink><a:srgbClr val="1D4ED8"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`,
        ),
        "ppt/slideMasters/slideMaster1.xml": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="${aNs}" xmlns:r="${rNs}" xmlns:p="${pNs}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${masterPhShapesXml}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`,
        ),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}"><Relationship Id="rId1" Type="${rNs}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${rNs}/theme" Target="../theme/theme1.xml"/></Relationships>`,
        ),
        "ppt/slideLayouts/slideLayout1.xml": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="${aNs}" xmlns:r="${rNs}" xmlns:p="${pNs}" type="blank"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
        ),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}"><Relationship Id="rId1" Type="${rNs}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`,
        ),
        "ppt/slides/slide1.xml": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="${aNs}" xmlns:r="${rNs}" xmlns:p="${pNs}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
        ),
        "ppt/slides/_rels/slide1.xml.rels": strToU8(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}"><Relationship Id="rId1" Type="${rNs}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`,
        ),
      });

    const validResult = await validatePptx(
      makeArchive(validMasterPlaceholders),
    );
    assert.deepEqual(validResult.errors, []);

    for (const [label, badPhXml, expectedSnippet] of [
      ['type="obj"', '<p:ph type="obj" idx="10"/>', '"obj"'],
      ['type="ctrTitle"', '<p:ph type="ctrTitle" idx="10"/>', '"ctrTitle"'],
      ["omitted type", '<p:ph idx="10"/>', "omitted"],
    ] as const) {
      const invalidResult = await validatePptx(
        makeArchive(
          `${validMasterPlaceholders}${placeholderShape(8, "Invalid Master Role", badPhXml)}`,
        ),
      );
      const match = invalidResult.errors.find(
        (error) =>
          error.code === "invalid-master-placeholder-type" &&
          error.part === "ppt/slideMasters/slideMaster1.xml",
      );
      assert.ok(
        match !== undefined,
        `validatePptx must reject slideMaster1.xml containing ${label}`,
      );
      assert.ok(
        match.message.includes(expectedSnippet),
        `error message must identify ${label}: ${match.message}`,
      );
      assert.ok(
        match.message.includes(
          "desktop PowerPoint refuses to open slide masters with non-master placeholder roles",
        ),
        `error message must explain desktop PowerPoint rejection: ${match.message}`,
      );
    }
  });
});
