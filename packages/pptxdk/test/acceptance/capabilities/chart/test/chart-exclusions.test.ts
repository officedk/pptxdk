import assert from "node:assert/strict";

import { build, codegen, importPptx } from "@officedk/pptxdk";
import { chart, deck, shape, slide } from "@officedk/pptxdk/vanilla";
import type { ValidationResult } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const classic = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const modern = "http://schemas.microsoft.com/office/drawing/2014/chartex";
const modernRel =
  "http://schemas.microsoft.com/office/2014/relationships/chartEx";
const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const excludedGroups = [
  "area3DChart",
  "bar3DChart",
  "line3DChart",
  "pie3DChart",
  "surface3DChart",
  "surfaceChart",
];

it("rebuilds the surviving data and neighbors after classic and extended chart exclusions through both source targets", async () => {
  const doc = deck({ width: 450, height: 300 });
  const cases = [
    "classic",
    "direct",
    "empty",
    "fallback",
    "root",
    "relationship",
    "wrongRelationship",
    "wrongRoot",
  ] as const;
  for (const id of cases)
    doc.append(
      slide({ id }).append(
        chart({
          name: "Subject",
          style: { width: 350, height: 200 },
          legend: "bottom",
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["One", "Two"] },
              series: [
                {
                  name: "Counts",
                  values: [1, 3],
                  points: { 1: { color: "#224466" } },
                },
              ],
            },
          ],
        }),
        shape({
          name: "Neighbor",
          geometry: "rect",
          style: { width: 12, height: 12 },
        }),
      ),
    );
  const files = unzipSync((await build(doc)).pptx);
  const extendedPart = "ppt/charts/extended.xml";
  const extended = strToU8(
    `<cx:chartSpace xmlns:cx="${modern}"><cx:chart/></cx:chartSpace>`,
  );
  files[extendedPart] = extended;
  files["[Content_Types].xml"] = strToU8(
    strFromU8(files["[Content_Types].xml"]!).replace(
      "</Types>",
      `<Override PartName="/${extendedPart}" ContentType="application/vnd.ms-office.chartex+xml"/></Types>`,
    ),
  );
  for (const [index, id] of cases.entries()) {
    const n = index + 1;
    const part = `ppt/charts/chart${n}.xml`;
    const slidePart = `ppt/slides/slide${n}.xml`;
    const rels = `ppt/slides/_rels/slide${n}.xml.rels`;
    const original = strFromU8(files[slidePart]!);
    const frame = original.match(/<p:graphicFrame>.*?<\/p:graphicFrame>/su)![0];
    const modernFrame = frame
      .replaceAll(classic, modern)
      .replace("<c:chart xmlns:c=", "<cx:chart xmlns:cx=");
    if (id === "classic") {
      const xml = strFromU8(files[part]!)
        .replace(
          "<c:barChart>",
          excludedGroups.map((name) => `<c:${name}/>`).join("") +
            "<c:barChart>",
        )
        .replace(
          /<c:cat>.*?<\/c:cat>/su,
          '<c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>One</c:v></c:pt><c:pt idx="1"><c:v>Two</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>Year</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>',
        )
        .replace('<c:bubble3D val="0"/>', '<c:bubble3D val="1"/>')
        .replace(
          '<a:solidFill><a:srgbClr val="224466"/></a:solidFill>',
          '<a:pattFill prst="pct25"/>',
        )
        .replace("</c:legend>", "<c:spPr><a:blipFill/></c:spPr></c:legend>")
        .replace(
          "</c:ser>",
          '<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}"><c14:invertSolidFillFmt xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:spPr/></c14:invertSolidFillFmt></c:ext></c:extLst></c:ser>',
        );
      files[part] = strToU8(xml);
    } else if (id === "empty" || id === "fallback") {
      files[rels] = strToU8(
        strFromU8(files[rels]!).replace(
          "</Relationships>",
          `<Relationship Id="rIdModern" Type="${modernRel}" Target="../charts/extended.xml"/></Relationships>`,
        ),
      );
      const preferred = modernFrame.replace(
        /r:id="[^"]+"/u,
        'r:id="rIdModern"',
      );
      const fallback = id === "empty" ? "" : frame;
      files[slidePart] = strToU8(
        original.replace(
          frame,
          `<mc:AlternateContent xmlns:mc="${mc}" xmlns:cx="${modern}"><mc:Choice Requires="cx">${preferred}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`,
        ),
      );
    } else if (id === "wrongRoot") {
      files[part] = strToU8(
        strFromU8(files[part]!).replaceAll("c:chartSpace", "c:otherRoot"),
      );
    } else {
      if (id !== "root") {
        files[rels] = strToU8(
          strFromU8(files[rels]!).replace(
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"',
            modernRel + '"',
          ),
        );
      }
      if (id !== "wrongRelationship") files[part] = extended;
      if (id === "direct")
        files[slidePart] = strToU8(original.replace(frame, modernFrame));
    }
  }
  const imported = await importPptx(zipSync(files));
  const diagnostics = imported.report.diagnostics;
  const classicLosses = diagnostics.filter(
    (d) => d.location.part === "ppt/charts/chart1.xml",
  );
  assert.deepEqual(
    classicLosses
      .map((d) =>
        "localName" in d
          ? d.localName
          : d.code === "compatibility-fallback"
            ? d.preferredMechanism
            : d.code,
      )
      .sort(),
    [
      ...excludedGroups,
      "bubble3D",
      "multiLvlStrRef",
      "pattFill",
      "blipFill",
      "invertSolidFillFmt",
    ].sort(),
  );
  for (const d of classicLosses) {
    assert.equal(d.category, "unsupported");
    assert.ok(d.location.xpath);
  }
  for (const [index, id] of cases.entries()) {
    if (id === "classic") continue;
    const losses = diagnostics.filter((d) => d.location.slideIndex === index);
    assert.equal(losses.length, 1, id);
    const loss = losses[0]!;
    assert.equal(
      loss.code,
      id === "fallback"
        ? "compatibility-fallback"
        : id === "wrongRoot"
          ? "corrupt-part"
          : id === "wrongRelationship"
            ? "broken-relationship"
            : "unsupported-mechanism",
      id,
    );
    if (loss.code === "compatibility-fallback")
      assert.equal(loss.selectedFallback, "chart");
    if (id === "root" || id === "relationship")
      assert.equal(loss.location.xpath, "/cx:chartSpace");
  }
  function check(validation: ValidationResult) {
    assert.deepEqual(validation.errors, []);
    for (const [index, id] of cases.entries()) {
      const retained = id === "classic" || id === "fallback";
      const objects = validation.slides[index]!.objects;
      assert.deepEqual(
        objects.map((o) => o.name),
        retained ? ["Subject", "Neighbor"] : ["Neighbor"],
      );
      if (retained) {
        const result = objects[0]?.chart;
        assert.deepEqual(result?.types, ["barChart"]);
        assert.deepEqual(result?.series[0]?.categories, ["One", "Two"]);
        assert.deepEqual(result?.embeddedWorkbook?.series[0]?.values, [1, 3]);
      }
    }
  }
  const generated = (["vanilla", "react"] as const).map((target) => ({
    scenarioId: "classic-chart-exclusions",
    originLabel: "roundtrip-imported" as const,
    result: codegen(imported.document, { target }),
    assertRebuilt: check,
  }));
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    generated,
    ["classic-chart-exclusions"],
    "roundtrip-imported",
  );
  assert.equal(batch.relocatedRebuildCount, 2);
});
