import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { groupCapability } from "@pptxdk/core/capabilities/group";
import { deck, group, shape, slide } from "@pptxdk/core/document";
import { CommonNode, RichTextContainer } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { createImporter } from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { paint } from "../../../adapters.ts";

const resolveDocument = createResolver(documentCapabilities);
const importDocument = createImporter(documentCapabilities);
const emuPerPx = 9525;

function replaceSlide1Xml(pptx: Uint8Array, spTreeBodyXml: string): Uint8Array {
  const parts = unzipSync(pptx);
  const slide1 = strFromU8(parts["ppt/slides/slide1.xml"]!);
  const startMarker = "<p:spTree>";
  const endMarker = "</p:spTree>";
  const start = slide1.indexOf(startMarker);
  const end = slide1.indexOf(endMarker);
  assert.ok(start >= 0 && end > start, "Expected <p:spTree> in slide1.xml");
  const header = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
  const updatedSlide1 = `${slide1.slice(0, start + startMarker.length)}${header}${spTreeBodyXml}${slide1.slice(end)}`;
  parts["ppt/slides/slide1.xml"] = strToU8(updatedSlide1);
  return zipSync(parts);
}

function findNodesByType(
  root: CommonNode,
  type: string,
): readonly CommonNode[] {
  const result: CommonNode[] = [];
  const visit = (node: CommonNode): void => {
    if (node.type === type) result.push(node);
    for (const child of node.children) {
      if (child instanceof CommonNode) visit(child);
    }
  };
  visit(root);
  return result;
}

describe("Group OOXML import", () => {
  it("imports native group members through the selected shape-tree capabilities", async () => {
    const doc = deck().append(
      slide({ id: "group-with-member" }).append(
        group().append(
          shape({
            style: {
              position: "absolute",
              left: 10,
              top: 12,
              width: 30,
              height: 35,
            },
          }),
        ),
      ),
    );
    const pptx = (await emit(await resolveDocument(doc))).pptx;
    const full = await importDocument(pptx);
    assert.deepEqual(full.report.diagnostics, []);
    assert.equal(findNodesByType(full.document, "group").length, 1);
    assert.equal(
      findNodesByType(full.document, "group")[0]?.children[0]?.type,
      "shape",
    );

    const cropped = await createImporter([groupCapability])(pptx);
    assert.equal(findNodesByType(cropped.document, "shape").length, 0);
    assert.ok(
      cropped.report.diagnostics.some(
        (item) =>
          item.code === "unsupported-mechanism" && item.localName === "sp",
      ),
    );
  });

  it("maps external nested <p:grpSp> (chOff, chExt) -> (off, ext) affine transforms and ignores blank txBody", async () => {
    const base = deck({ width: 640, height: 360 }).append(
      slide({ id: "external-group" }).append(
        shape({
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 20,
            height: 20,
            background: "#000000",
          },
        }),
      ),
    );
    const basePptx = (await emit(await resolveDocument(base))).pptx;

    const externalGrpXml = `<p:grpSp>
      <p:nvGrpSpPr><p:cNvPr id="10" name="Scaled Cluster"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm rot="900000"><a:off x="${100 * emuPerPx}" y="${50 * emuPerPx}"/><a:ext cx="${200 * emuPerPx}" cy="${100 * emuPerPx}"/><a:chOff x="0" y="0"/><a:chExt cx="${100 * emuPerPx}" cy="${50 * emuPerPx}"/></a:xfrm><a:effectLst/></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="11" name="Scaled Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="${10 * emuPerPx}" y="${10 * emuPerPx}"/><a:ext cx="${40 * emuPerPx}" cy="${20 * emuPerPx}"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst></a:prstGeom>
          <a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr></a:solidFill>
        </p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="91440" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>
      </p:sp>
      <p:grpSp>
        <p:nvGrpSpPr><p:cNvPr id="12" name="Nested Subcluster"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr><a:xfrm><a:off x="${50 * emuPerPx}" y="${5 * emuPerPx}"/><a:ext cx="${50 * emuPerPx}" cy="${40 * emuPerPx}"/><a:chOff x="${10 * emuPerPx}" y="${20 * emuPerPx}"/><a:chExt cx="${50 * emuPerPx}" cy="${40 * emuPerPx}"/></a:xfrm></p:grpSpPr>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="13" name="Nested Label"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="${20 * emuPerPx}" y="${30 * emuPerPx}"/><a:ext cx="${25 * emuPerPx}" cy="${10 * emuPerPx}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
          <p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>Hello</a:t></a:r></a:p></p:txBody>
        </p:sp>
      </p:grpSp>
    </p:grpSp>`;

    const externalPptx = replaceSlide1Xml(basePptx, externalGrpXml);
    const imported = await importDocument(externalPptx);
    assert.deepEqual(imported.report.diagnostics, []);

    const resolution = await resolveDocument(imported.document);
    const reemitted = await emit(resolution);
    const validation = await validatePptx(reemitted.pptx);
    assert.deepEqual(validation.errors, []);

    const outer = validation.slides[0]!.objects[0]!;
    assert.equal(outer.kind, "group");
    assert.equal(outer.name, "Scaled Cluster");
    assert.equal(outer.rotationDegrees, 15);
    assert.deepEqual(
      outer.members?.map((m) => m.name),
      ["Scaled Card", "Nested Subcluster"],
    );

    const card = outer.members[0]!;
    assert.equal(card.geometry, "roundRect");
    assert.equal(card.text, undefined);
    assert.deepEqual(card.boxEmu, {
      x: 120 * emuPerPx,
      y: 70 * emuPerPx,
      width: 80 * emuPerPx,
      height: 40 * emuPerPx,
    });

    const nestedGroup = outer.members[1]!;
    assert.equal(nestedGroup.kind, "group");
    const label = nestedGroup.members![0]!;
    assert.equal(label.name, "Nested Label");
    assert.equal(label.text?.text, "Hello");
    assert.deepEqual(label.boxEmu, {
      x: 220 * emuPerPx,
      y: 80 * emuPerPx,
      width: 50 * emuPerPx,
      height: 20 * emuPerPx,
    });

    const groups = findNodesByType(imported.document, "group");
    assert.equal(groups.length, 2);
  });

  it("supports post-import editing of an individual Shape and an individual Group member", async () => {
    const initial = deck({ width: 640, height: 360 }).append(
      slide({ id: "post-edit" }).append(
        shape({
          id: "solo",
          name: "Solo Shape",
          geometry: "rect",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 120,
            height: 70,
            background: "#2563EB",
          },
        }),
        group({ id: "cluster", name: "Editable Cluster" }).append(
          shape({
            id: "left",
            name: "Left Member",
            geometry: "rect",
            style: {
              position: "absolute",
              left: 200,
              top: 40,
              width: 80,
              height: 60,
              background: "#10B981",
            },
          }),
          shape({
            id: "right",
            name: "Right Member",
            geometry: "diamond",
            style: {
              position: "absolute",
              left: 310,
              top: 40,
              width: 80,
              height: 60,
              background: "#F59E0B",
            },
          }),
        ),
      ),
    );

    const emitted = (await emit(await resolveDocument(initial))).pptx;
    const imported = await importDocument(emitted);
    assert.deepEqual(imported.report.diagnostics, []);

    const shapes = findNodesByType(imported.document, "shape");
    const soloNode = shapes.find((n) => n.props["name"] === "Solo Shape")!;
    const rightMemberNode = shapes.find(
      (n) => n.props["name"] === "Right Member",
    )!;

    soloNode
      .set({
        name: "Edited Solo",
        geometry: "hexagon",
      })
      .style({ left: 40, width: 150, background: "#DC2626" });
    rightMemberNode
      .set({
        name: "Edited Member",
        geometry: "ellipse",
      })
      .style({ top: 80, background: "#0EA5E9" });

    const editedResolution = await resolveDocument(imported.document);
    const editedEmit = await emit(editedResolution);
    const editedPaint = await paint(editedResolution);
    const editedValidation = await validatePptx(editedEmit.pptx);

    assert.deepEqual(editedValidation.errors, []);
    assert.deepEqual(editedPaint.pages[0]?.errors, []);
    assert.ok(editedPaint.pages[0]?.png instanceof Uint8Array);
    assert.ok(editedPaint.pages[0]?.svg?.includes('fill="#DC2626"'));
    assert.ok(editedPaint.pages[0]?.svg?.includes('fill="#0EA5E9"'));

    const editedSolo = editedValidation.slides[0]!.objects[0]!;
    assert.equal(editedSolo.name, "Edited Solo");
    assert.equal(editedSolo.geometry, "hexagon");
    assert.deepEqual(editedSolo.boxEmu, {
      x: 40 * emuPerPx,
      y: 24 * emuPerPx,
      width: 150 * emuPerPx,
      height: 70 * emuPerPx,
    });

    const editedGroup = editedValidation.slides[0]!.objects[1]!;
    assert.equal(editedGroup.kind, "group");
    assert.equal(editedGroup.members?.[0]?.name, "Left Member");
    assert.equal(editedGroup.members?.[1]?.name, "Edited Member");
    assert.equal(editedGroup.members?.[1]?.geometry, "ellipse");
    assert.equal(editedGroup.members?.[1]?.boxEmu?.y, 80 * emuPerPx);

    assert.ok(soloNode instanceof RichTextContainer);
    soloNode.content("Updated Shape Copy");
    const textEditedValidation = await validatePptx(
      (await emit(await resolveDocument(imported.document))).pptx,
    );
    assert.equal(
      textEditedValidation.slides[0]!.objects[0]?.text?.text,
      "Updated Shape Copy",
    );
  });
});
