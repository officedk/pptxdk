import assert from "node:assert/strict";

import { importPptx } from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk";
import { strToU8, zipSync } from "fflate";
import { describe, it } from "vitest";

import {
  A_NS,
  OPC_REL_NS,
  P_NS,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
  R_NS,
} from "./helpers.ts";

function packageWithShapes(shapeTreeXml: string): Uint8Array {
  return zipSync({
    "_rels/.rels": strToU8(
      `<Relationships xmlns="${OPC_REL_NS}"><Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/></Relationships>`,
    ),
    "ppt/presentation.xml": strToU8(
      `<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    ),
    "ppt/_rels/presentation.xml.rels": strToU8(
      `<Relationships xmlns="${OPC_REL_NS}"><Relationship Id="rId2" Type="${REL_SLIDE}" Target="slides/slide1.xml"/></Relationships>`,
    ),
    "ppt/slides/slide1.xml": strToU8(
      `<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:cSld name="connectors"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapeTreeXml}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    ),
  });
}

const connector = (id: number, name: string, cx: number, cy: number) => `
<p:cxnSp>
  <p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
  <p:spPr>
    <a:xfrm><a:off x="9525" y="19050"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
    <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
    <a:ln w="12700"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:ln>
  </p:spPr>
  <p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>
</p:cxnSp>`;

const shape = (id: number, name: string, cx: number, cy: number) => `
<p:sp>
  <p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="9525" y="19050"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
  </p:spPr>
</p:sp>`;

describe("Connector and single-axis zero-extent import", () => {
  it("imports single-axis zero-extent connectors and shapes while rejecting 0x0 extents", async () => {
    const pptx = packageWithShapes(
      connector(2, "Horizontal", 952500, 0) +
        connector(3, "Vertical", 0, 952500) +
        connector(4, "Degenerate", 0, 0) +
        shape(5, "ZeroHeightShape", 952500, 0),
    );

    const result = await importPptx(pptx);
    const slide = result.document.children.find(
      (node): node is CommonNode =>
        node instanceof CommonNode && node.kind === "slide",
    );
    assert.ok(slide);

    const horizontal = slide.children.find(
      (node) =>
        node instanceof CommonNode &&
        node.kind === "line" &&
        node.props["name"] === "Horizontal",
    );
    assert.ok(horizontal instanceof CommonNode);
    assert.deepEqual(JSON.parse(JSON.stringify(horizontal.props["style"])), {
      position: "absolute",
      left: 1,
      top: 2,
      width: 100,
      height: 0,
    });

    const vertical = slide.children.find(
      (node) =>
        node instanceof CommonNode &&
        node.kind === "line" &&
        node.props["name"] === "Vertical",
    );
    assert.ok(vertical instanceof CommonNode);
    assert.equal(
      (vertical.props["style"] as { readonly height?: number }).height,
      100,
    );

    const invalidExtents = result.report.diagnostics.filter(
      (diagnostic) => diagnostic.code === "invalid-xml-value",
    );
    assert.equal(invalidExtents.length, 2);
    assert.ok(
      invalidExtents.every(
        (diagnostic) => diagnostic.category === "corrupt-input",
      ),
    );
    assert.equal(
      slide.children.some(
        (node) =>
          node instanceof CommonNode && node.props["name"] === "Degenerate",
      ),
      false,
    );
    assert.equal(
      slide.children.some(
        (node) =>
          node instanceof CommonNode &&
          node.props["name"] === "ZeroHeightShape",
      ),
      false,
    );
  });
});
