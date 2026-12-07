import assert from "node:assert/strict";

import { importPptx } from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk";
import { strToU8, zipSync } from "fflate";
import { describe, it } from "vitest";

import {
  A_NS,
  DIAGRAM_NS,
  MC_NS,
  OPC_REL_NS,
  P_NS,
  REL_HYPERLINK,
  REL_IMAGE,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
  R_NS,
} from "./helpers.ts";

function buildTestPptx(
  entries: Record<string, string | Uint8Array>,
): Uint8Array {
  const normalized: Record<string, Uint8Array> = {};
  for (const [key, value] of Object.entries(entries)) {
    normalized[key] = typeof value === "string" ? strToU8(value) : value;
  }
  return zipSync(normalized);
}

function baseDeckEntries(
  slide1Xml: string,
  slide1RelsXml?: string,
): Record<string, string | Uint8Array> {
  return {
    "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/>
</Relationships>`,
    "ppt/presentation.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`,
    "ppt/_rels/presentation.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId2" Type="${REL_SLIDE}" Target="slides/slide1.xml"/>
</Relationships>`,
    "ppt/slides/slide1.xml": slide1Xml,
    ...(slide1RelsXml === undefined
      ? {}
      : { "ppt/slides/_rels/slide1.xml.rels": slide1RelsXml }),
  };
}

function collectNodes(root: CommonNode): CommonNode[] {
  const nodes = [root];
  for (const child of root.children) {
    if (child instanceof CommonNode) nodes.push(...collectNodes(child));
  }
  return nodes;
}

describe("Import recovery, resources, and mc:AlternateContent", () => {
  it("selects mc:Fallback when mc:Choice Requires an unsupported namespace and records compatibility-fallback", async () => {
    const pptx = buildTestPptx(
      baseDeckEntries(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}" xmlns:mc="${MC_NS}" xmlns:dgm="${DIAGRAM_NS}" mc:Ignorable="dgm">
  <p:cSld name="fallback-slide">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <mc:AlternateContent>
        <mc:Choice Requires="dgm">
          <p:graphicFrame>
            <p:nvGraphicFramePr><p:cNvPr id="4" name="SmartArt"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          </p:graphicFrame>
        </mc:Choice>
        <mc:Fallback>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="5" name="FallbackShape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="95250" y="190500"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
          </p:sp>
        </mc:Fallback>
      </mc:AlternateContent>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`),
    );

    const result = await importPptx(pptx);
    const slideNode = result.document.children[0]!;
    assert.ok(slideNode instanceof CommonNode);
    assert.equal(slideNode.children.length, 1);
    const child = slideNode.children[0]!;
    assert.ok(child instanceof CommonNode);
    assert.equal(child.props["name"], "FallbackShape");

    const fallbackDiag = result.report.diagnostics.find(
      (d) => d.code === "compatibility-fallback",
    );
    assert.ok(fallbackDiag !== undefined);
    assert.equal(fallbackDiag.category, "unsupported");
    assert.equal(fallbackDiag.disposition, "fallback");
    assert.equal(fallbackDiag.location.slideIndex, 0);
    assert.equal(fallbackDiag.loss.lost, "native-mechanism");
    assert.equal(fallbackDiag.loss.retainedAs, "shape");
    // Rejected mc:Choice subtree must not emit noisy unconsumed-xml diagnostics.
    assert.equal(
      result.report.diagnostics.some((d) => d.code === "unconsumed-xml"),
      false,
    );
  });

  it("reports missing internal image targets and imports external image and hyperlink relationships", async () => {
    const pptx = buildTestPptx(
      baseDeckEntries(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:cSld name="rels">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="2" name="Missing"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="3" name="External"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:link="rId2"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Link"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Docs</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_IMAGE}" Target="../media/missing.png"/>
  <Relationship Id="rId2" Type="${REL_IMAGE}" Target="https://example.com/photo.png" TargetMode="External"/>
  <Relationship Id="rId3" Type="${REL_HYPERLINK}" Target="https://example.com/docs" TargetMode="External"/>
</Relationships>`,
      ),
    );

    const result = await importPptx(pptx);
    const missing = result.report.diagnostics.find(
      (diagnostic) => diagnostic.code === "missing-target-part",
    );
    assert.ok(missing !== undefined);
    assert.equal(missing.targetPart, "ppt/media/missing.png");

    const imported = collectNodes(result.document)
      .map((node) => JSON.stringify(node.props))
      .join("\n");
    assert.match(imported, /https:\/\/example\.com\/photo\.png/u);
    assert.equal(result.report.slideCount, 1);
  });

  it("keeps valid run attributes while emitting invalid-xml-value for an invalid @kern", async () => {
    const deckFor = (runAttributes: string) =>
      buildTestPptx(
        baseDeckEntries(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:cSld name="kern">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" ${runAttributes}/><a:t>Kerning</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`),
      );

    const valid = await importPptx(deckFor('sz="1400" b="1" kern="100"'));
    assert.equal(
      valid.report.diagnostics.some((d) => d.code === "invalid-xml-value"),
      false,
    );
    assert.match(
      collectNodes(valid.document)
        .map((node) => JSON.stringify(node.props))
        .join("\n"),
      /14/u,
    );

    for (const badValue of ["-100", "abc", "500000"]) {
      const invalid = await importPptx(
        deckFor(`sz="1400" kern="${badValue}" i="1"`),
      );
      const diagnostic = invalid.report.diagnostics.find(
        (d) => d.code === "invalid-xml-value",
      );
      assert.ok(diagnostic !== undefined, badValue);
      assert.equal(diagnostic.attributeOrElement, "@kern");
      assert.equal(diagnostic.rawValue, badValue);
      assert.ok(
        collectNodes(invalid.document).some((node) =>
          JSON.stringify(node.props).includes("italic"),
        ),
      );
    }
  });

  it("yields to the macrotask queue between slides so AbortSignal cancellation is observed", async () => {
    const slideXml = `<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>`;
    const pptx = buildTestPptx({
      "_rels/.rels": `<Relationships xmlns="${OPC_REL_NS}"><Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/></Relationships>`,
      "ppt/presentation.xml": `<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst></p:presentation>`,
      "ppt/_rels/presentation.xml.rels": `<Relationships xmlns="${OPC_REL_NS}"><Relationship Id="rId1" Type="${REL_SLIDE}" Target="slides/slide1.xml"/><Relationship Id="rId2" Type="${REL_SLIDE}" Target="slides/slide2.xml"/></Relationships>`,
      "ppt/slides/slide1.xml": slideXml,
      "ppt/slides/slide2.xml": slideXml,
    });
    const controller = new AbortController();
    const reason = new Error("aborted between imported slides");
    const pending = importPptx(pptx, { signal: controller.signal });
    setImmediate(() => controller.abort(reason));
    await assert.rejects(pending, (error: unknown) => error === reason);
  });
});
