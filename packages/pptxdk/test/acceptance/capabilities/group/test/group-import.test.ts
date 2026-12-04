import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { createMorphScope, documentCapabilities } from "@pptxdk/core";
import type { ChartProps } from "@pptxdk/core/capabilities/chart";
import { groupCapability } from "@pptxdk/core/capabilities/group";
import {
  cell,
  chart,
  deck,
  font,
  group,
  row,
  shape,
  slide,
  table,
} from "@pptxdk/core/document";
import { BuildError, CommonNode, RichTextContainer } from "@pptxdk/core/kernel";
import { createCodegen, createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { createImporter } from "@pptxdk/core/stages";
import { validatePptx, type ValidationResult } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { paint } from "../../../adapters.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const codegenDocument = createCodegen(documentCapabilities);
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

  it("maps external nested <p:grpSp> (chOff, chExt) -> (off, ext) affine transforms and keeps empty shape text editable", async () => {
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
    assert.equal(card.text?.text, "");
    assert.deepEqual(card.text?.paragraphs[0]?.runs, []);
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

  it("restores an editable chart and manual plot area inside nested native groups", async () => {
    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "nested-chart" }).append(
        chart({
          name: "Nested Chart",
          legend: false,
          style: {
            position: "absolute",
            left: 20,
            top: 30,
            width: 100,
            height: 80,
          },
          plotArea: { layout: { left: 10, top: 20, width: 70, height: 40 } },
          groups: [
            {
              kind: "pie",
              data: { kind: "shared-categories", categories: ["East", "West"] },
              series: [
                {
                  name: "Sales",
                  values: [1, 3],
                  points: { 0: { color: "#D11B72" } },
                },
              ],
            },
          ],
        }),
        shape({
          name: "Neighbor",
          style: {
            position: "absolute",
            left: 110,
            top: 20,
            width: 12,
            height: 12,
          },
        }),
      ),
    );
    const pptx = (await emit(await resolveDocument(doc))).pptx;
    const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
    const frame = slideXml.match(
      /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/u,
    )?.[0];
    const neighbor = slideXml.match(/<p:sp>[\s\S]*?<\/p:sp>/u)?.[0];
    assert.ok(frame && neighbor);
    assert.doesNotMatch(frame, /noGrp=/u);

    const outer = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="${100 * emuPerPx}" y="${50 * emuPerPx}"/><a:ext cx="${400 * emuPerPx}" cy="${100 * emuPerPx}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * emuPerPx}" cy="${100 * emuPerPx}"/></a:xfrm></p:grpSpPr>
      <p:grpSp><p:nvGrpSpPr><p:cNvPr id="11" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr><a:xfrm><a:off x="${25 * emuPerPx}" y="${10 * emuPerPx}"/><a:ext cx="${120 * emuPerPx}" cy="${160 * emuPerPx}"/><a:chOff x="${10 * emuPerPx}" y="${20 * emuPerPx}"/><a:chExt cx="${120 * emuPerPx}" cy="${80 * emuPerPx}"/></a:xfrm></p:grpSpPr>
        ${frame}${neighbor}
      </p:grpSp></p:grpSp>`;
    const imported = await importDocument(replaceSlide1Xml(pptx, outer));
    assert.deepEqual(imported.report.diagnostics, []);
    const inner = findNodesByType(imported.document, "group")[1]!;
    assert.deepEqual(
      inner.children.map((member) => member.type),
      ["chart", "shape"],
    );

    const node = findNodesByType(imported.document, "chart")[0]!;
    assert.deepEqual(
      { ...(node.props["plotArea"] as ChartProps["plotArea"])?.layout },
      {
        left: 20,
        top: 40,
        width: 140,
        height: 80,
      },
    );
    const groups = node.props["groups"] as ChartProps["groups"];
    const pie = groups[0];
    assert.ok(pie?.kind === "pie");
    const series = pie.series[0]!;
    assert.deepEqual(series.values, [1, 3]);
    node.set({ groups: [{ ...pie, series: [{ ...series, values: [2, 3] }] }] });

    const resolution = await resolveDocument(imported.document);
    const preview = await paint(resolution);
    assert.deepEqual(preview.pages[0]?.errors, []);
    assert.match(preview.pages[0]?.svg ?? "", /fill="#D11B72"/u);
    const assertRebuilt = (
      validation: ValidationResult,
      rebuilt: Uint8Array,
    ): void => {
      assert.deepEqual(validation.errors, []);
      const innerGroup = validation.slides[0]?.objects[0]?.members?.[0];
      assert.deepEqual(
        innerGroup?.members?.map((member) => member.name),
        ["Nested Chart", "Neighbor"],
      );
      assert.deepEqual(innerGroup?.members?.[0]?.boxEmu, {
        x: 170 * emuPerPx,
        y: 80 * emuPerPx,
        width: 200 * emuPerPx,
        height: 160 * emuPerPx,
      });
      const parts = unzipSync(rebuilt);
      const rebuiltSlide = strFromU8(parts["ppt/slides/slide1.xml"]!);
      assert.doesNotMatch(rebuiltSlide, /<a:graphicFrameLocks[^>]*noGrp=/u);
      const chartXml = strFromU8(parts["ppt/charts/chart1.xml"]!);
      assert.match(
        chartXml,
        /<c:manualLayout>[\s\S]*?<c:x val="0.1"\/><c:y val="0.25"\/><c:w val="0.7"\/><c:h val="0.5"\/><\/c:manualLayout>/u,
      );
      assert.match(
        chartXml,
        /<c:numCache>[\s\S]*?<c:pt idx="0"><c:v>2<\/c:v><\/c:pt>/u,
      );
    };
    const rebuilt = (await emit(resolution)).pptx;
    assertRebuilt(await validatePptx(rebuilt), rebuilt);
    const scenarioId = "nested-group-chart";
    const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
      (["vanilla", "react"] as const).map((target) => ({
        scenarioId,
        originLabel: "roundtrip-imported",
        result: codegenDocument(imported.document, { target }),
        assertRebuilt,
      })),
      [scenarioId],
      "roundtrip-imported",
    );
    assert.equal(batch.relocatedRebuildCount, 2);
  });

  it("round-trips editable table cells and scaled tracks through nested native groups", async () => {
    const doc = deck({
      width: 640,
      height: 360,
      theme: { fonts: { minor: "Jost*" } },
    }).append(
      slide({ id: "nested-table" }).append(
        table({
          name: "Nested Table",
          columns: [30, 70],
          style: { position: "absolute", left: 20, top: 30, width: 100 },
        }).append(
          row({ style: { height: 30 } }).append(
            cell("East", { style: { background: "#D11B72" } }),
            cell("1"),
          ),
          row({ style: { height: 50 } }).append(cell("West"), cell("3")),
        ),
      ),
    );
    const initial = (await emit(await resolveDocument(doc))).pptx;
    const initialValidation = await validatePptx(initial);
    assert.deepEqual(initialValidation.errors, []);
    assert.deepEqual(initialValidation.slides[0]?.objects[0]?.boxEmu, {
      x: 20 * emuPerPx,
      y: 30 * emuPerPx,
      width: 100 * emuPerPx,
      height: 80 * emuPerPx,
    });
    const slideXml = strFromU8(unzipSync(initial)["ppt/slides/slide1.xml"]!);
    const frame = slideXml.match(
      /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/u,
    )?.[0];
    assert.ok(frame);
    assert.doesNotMatch(frame, /noGrp=/u);

    const independentFrame = frame.replace(
      `<a:ext cx="${100 * emuPerPx}" cy="${80 * emuPerPx}"/>`,
      `<a:ext cx="${120 * emuPerPx}" cy="${50 * emuPerPx}"/>`,
    );
    assert.notEqual(independentFrame, frame);
    const outer = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="${100 * emuPerPx}" y="${50 * emuPerPx}"/><a:ext cx="${400 * emuPerPx}" cy="${100 * emuPerPx}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * emuPerPx}" cy="${100 * emuPerPx}"/></a:xfrm></p:grpSpPr>
      <p:grpSp><p:nvGrpSpPr><p:cNvPr id="11" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr><a:xfrm><a:off x="${35 * emuPerPx}" y="${30 * emuPerPx}"/><a:ext cx="${120 * emuPerPx}" cy="${100 * emuPerPx}"/><a:chOff x="${20 * emuPerPx}" y="${30 * emuPerPx}"/><a:chExt cx="${120 * emuPerPx}" cy="${50 * emuPerPx}"/></a:xfrm></p:grpSpPr>
        ${independentFrame}
      </p:grpSp></p:grpSp>`;
    const external = replaceSlide1Xml(initial, outer);
    assert.deepEqual((await validatePptx(external)).errors, []);
    const imported = await importDocument(external);
    assert.deepEqual(imported.report.diagnostics, []);
    const node = findNodesByType(imported.document, "table")[0]!;
    const editableRow = node.children[1];
    assert.ok(editableRow instanceof CommonNode);
    const editableCell = editableRow.children[1];
    assert.ok(editableCell instanceof RichTextContainer);
    editableCell.content("8");

    const assertRebuilt = (
      validation: ValidationResult,
      rebuilt: Uint8Array,
    ): void => {
      assert.deepEqual(validation.errors, []);
      const outerGroup = validation.slides[0]?.objects[0];
      const innerGroup = outerGroup?.members?.[0];
      assert.equal(outerGroup?.name, "Outer");
      assert.equal(innerGroup?.name, "Inner");
      const restored = innerGroup?.members?.[0];
      assert.equal(restored?.name, "Nested Table");
      assert.deepEqual(restored?.boxEmu, {
        x: 170 * emuPerPx,
        y: 80 * emuPerPx,
        width: 240 * emuPerPx,
        height: 100 * emuPerPx,
      });
      assert.deepEqual(innerGroup?.boxEmu, restored?.boxEmu);
      assert.deepEqual(restored?.table?.columnWidthsEmu, [
        60 * emuPerPx,
        140 * emuPerPx,
      ]);
      assert.deepEqual(restored?.table?.rowHeightsEmu, [
        60 * emuPerPx,
        100 * emuPerPx,
      ]);
      assert.deepEqual(restored?.table?.cells, [
        ["East", "1"],
        ["West", "8"],
      ]);
      const rebuiltSlide = strFromU8(
        unzipSync(rebuilt)["ppt/slides/slide1.xml"]!,
      );
      assert.doesNotMatch(rebuiltSlide, /<a:graphicFrameLocks[^>]*noGrp=/u);
    };
    const resolution = await resolveDocument(imported.document, {
      fonts: [
        font("Jost*", [
          {
            data: readFileSync(
              new URL(
                "../../../../assets/fonts/Jost-400-Book.ttf",
                import.meta.url,
              ),
            ),
          },
        ]),
      ],
    });
    const preview = await paint(resolution);
    assert.deepEqual(preview.pages[0]?.errors, []);
    assert.match(
      preview.pages[0]?.svg ?? "",
      /<rect x="170" y="80" width="60" height="60" fill="#D11B72"/u,
    );
    const rebuilt = (await emit(resolution)).pptx;
    assertRebuilt(await validatePptx(rebuilt), rebuilt);
    const scenarioId = "nested-group-table";
    const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
      (["vanilla", "react"] as const).map((target) => ({
        scenarioId,
        originLabel: "roundtrip-imported",
        result: codegenDocument(imported.document, { target }),
        assertRebuilt,
      })),
      [scenarioId],
      "roundtrip-imported",
    );
    assert.equal(batch.relocatedRebuildCount, 2);

    node.set({ morphKey: createMorphScope().handle("member") });
    await assert.rejects(
      resolveDocument(imported.document),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (diagnostic) =>
            diagnostic.code === "invalid-continuity" &&
            diagnostic.reason === "inside-group",
        ),
    );
  });

  it("omits graphic frames that scale outside writable bounds and keeps valid group members", async () => {
    const doc = deck().append(
      slide({ id: "group-boundaries" }).append(
        chart({
          name: "Valid Chart",
          legend: false,
          style: { width: 100, height: 80 },
          groups: [
            {
              kind: "pie",
              data: { kind: "shared-categories", categories: ["East", "West"] },
              series: [{ name: "Sales", values: [1, 3] }],
            },
          ],
        }),
        table({
          name: "Valid Table",
          columns: [80],
          style: { position: "absolute", left: 0, top: 0, width: 80 },
        }).append(row({ style: { height: 40 } }).append(cell())),
      ),
    );
    const pptx = (await emit(await resolveDocument(doc))).pptx;
    const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
    const [frame, tableFrame] =
      slideXml.match(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/gu) ?? [];
    assert.ok(frame && tableFrame);

    const collapsedFrame = frame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Chart"/u,
        '<p:cNvPr id="20" name="Collapsed Chart"',
      )
      .replace(/<a:ext cx="\d+"/u, '<a:ext cx="1"');
    const overflowingFrame = frame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Chart"/u,
        '<p:cNvPr id="21" name="Overflowing Chart"',
      )
      .replace(
        /(<a:ext cx="\d+" cy=")\d+"/u,
        (_match, prefix: string) => `${prefix}1500000000"`,
      );
    const placeholderFrame = frame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Chart"/u,
        '<p:cNvPr id="22" name="Placeholder Chart"',
      )
      .replace(/<p:nvPr\/>/u, '<p:nvPr><p:ph type="chart" idx="10"/></p:nvPr>');
    const collapsedColumn = tableFrame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Table"/u,
        '<p:cNvPr id="23" name="Collapsed Column"',
      )
      .replace(/<a:gridCol w="\d+"/u, '<a:gridCol w="1"');
    const overflowingRow = tableFrame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Table"/u,
        '<p:cNvPr id="24" name="Overflowing Row"',
      )
      .replace(/<a:tr h="\d+"/u, '<a:tr h="1500000000"');
    const placeholderTable = tableFrame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Table"/u,
        '<p:cNvPr id="25" name="Placeholder Table"',
      )
      .replace(/<p:nvPr\/>/u, '<p:nvPr><p:ph type="tbl" idx="11"/></p:nvPr>');
    const collapsedTableFrame = tableFrame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Table"/u,
        '<p:cNvPr id="26" name="Collapsed Table Frame"',
      )
      .replace(/<a:ext cx="\d+"/u, '<a:ext cx="1"');
    const overflowingTableFrame = tableFrame
      .replace(
        /<p:cNvPr id="\d+" name="Valid Table"/u,
        '<p:cNvPr id="27" name="Overflowing Table Frame"',
      )
      .replace(
        /(<a:ext cx="\d+" cy=")\d+"/u,
        (_match, prefix: string) => `${prefix}1500000000"`,
      );
    const groupedXml = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Scaled"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${20 * emuPerPx}" cy="${200 * emuPerPx}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * emuPerPx}" cy="${100 * emuPerPx}"/></a:xfrm></p:grpSpPr>
      ${collapsedFrame}${tableFrame}${frame}${placeholderFrame}${overflowingFrame}${collapsedColumn}${overflowingRow}${placeholderTable}${collapsedTableFrame}${overflowingTableFrame}
      </p:grpSp>`;

    const imported = await importDocument(replaceSlide1Xml(pptx, groupedXml));
    assert.deepEqual(
      imported.report.diagnostics.map(({ code, disposition }) => [
        code,
        disposition,
      ]),
      [
        ["invalid-xml-value", "omitted"],
        ["unsupported-mechanism", "omitted"],
        ["invalid-xml-value", "omitted"],
        ["invalid-xml-value", "omitted"],
        ["invalid-xml-value", "omitted"],
        ["unsupported-mechanism", "omitted"],
        ["invalid-xml-value", "omitted"],
        ["invalid-xml-value", "omitted"],
      ],
    );
    const groupNode = findNodesByType(imported.document, "group")[0]!;
    assert.deepEqual(
      groupNode.children.map((member) => member.type),
      ["table", "chart"],
    );
    const tableNode = findNodesByType(imported.document, "table")[0]!;
    assert.equal(tableNode.props["name"], "Valid Table");
    const validation = await validatePptx(
      (await emit(await resolveDocument(imported.document))).pptx,
    );
    assert.deepEqual(validation.errors, []);
    const restoredTable = validation.slides[0]?.objects[0]?.members?.[0];
    assert.deepEqual(restoredTable?.table?.columnWidthsEmu, [8 * emuPerPx]);
    assert.deepEqual(restoredTable?.table?.rowHeightsEmu, [80 * emuPerPx]);

    const node = findNodesByType(imported.document, "chart")[0]!;
    assert.equal(node.props["name"], "Valid Chart");

    node.set({ morphKey: createMorphScope().handle("member") });
    await assert.rejects(
      resolveDocument(imported.document),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (diagnostic) =>
            diagnostic.code === "invalid-continuity" &&
            diagnostic.reason === "inside-group",
        ),
    );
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
