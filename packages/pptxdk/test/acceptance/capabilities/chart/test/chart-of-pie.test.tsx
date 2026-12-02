import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import {
  createImporter,
  createCodegen,
  createResolver,
  emit,
} from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";
import { preview } from "../../../test-helpers.ts";
import {
  ofPieScenario,
  assertOfPieFile,
  assertOfPiePaint,
} from "./of-pie-scenario.tsx";

const data = {
  kind: "shared-categories",
  categories: ["A", "B", "C", "D"],
} as const;
const series = [{ name: "Units", values: [4, 1, 3, 2] }] as const;

it("writes one editable axisless series with the requested secondary plot and split rule", async () => {
  const variants = [
    { kind: "pieOfPie", split: { kind: "auto" } },
    { kind: "barOfPie", split: { kind: "position", count: 2 } },
    { kind: "pieOfPie", split: { kind: "value", threshold: 3 } },
    { kind: "barOfPie", split: { kind: "percent", threshold: 30 } },
    { kind: "pieOfPie", split: { kind: "custom", indices: [0, 2] } },
  ] as const;
  const resolve = createResolver([chartCapability]);
  const doc = deck().append(
    ...variants.map((v, i) =>
      slide({ id: `split-${i}` }).append(
        chart({
          groups: [{ ...v, data, series, gapWidth: 80, secondPlotSize: 65 }],
        }),
      ),
    ),
  );
  const parts = unzipSync((await emit(await resolve(doc))).pptx);
  const nativeSplit = [undefined, "pos", "val", "percent", "cust"];
  for (const [i, variant] of variants.entries()) {
    const xml = strFromU8(parts[`ppt/charts/chart${i + 1}.xml`]!);
    assert.match(xml, /<c:ofPieChart>/);
    assert.ok(
      xml.includes(
        `<c:ofPieType val="${variant.kind === "pieOfPie" ? "pie" : "bar"}"/>`,
      ),
    );
    assert.equal(xml.match(/<c:splitType val="([^"]+)"/)?.[1], nativeSplit[i]);
    assert.equal(
      xml.match(/<c:splitPos val="([^"]+)"/)?.[1],
      [undefined, "2", "3", "30", undefined][i],
    );
    if (i === 4)
      assert.match(
        xml,
        /<c:custSplit><c:secondPiePt val="0"\/><c:secondPiePt val="2"\/><\/c:custSplit>/,
      );
    assert.match(xml, /<c:secondPieSize val="65"\/>/);
    assert.match(xml, /<c:gapWidth val="80"\/>/);
    assert.equal(xml.match(/<c:ser>/g)?.length, 1);
    assert.doesNotMatch(xml, /<c:(?:catAx|valAx|firstSliceAng)\b/);
  }
});

it("recovers the native summary style and label at index N separately from the final source point", async () => {
  const resolve = createResolver([chartCapability]);
  const native = await emit(
    await resolve(
      deck().append(
        slide({ id: "summary" }).append(
          chart({
            groups: [
              {
                kind: "pieOfPie",
                data,
                series: [
                  {
                    ...series[0],
                    points: { 3: { color: "#102030", explosion: 9 } },
                  },
                ],
                split: { kind: "custom", indices: [0, 2] },
                summarySlice: {
                  label: "Long tail",
                  fill: "#BD3578",
                  border: { color: "#115599", width: 3 },
                  dataLabels: { position: "center" },
                },
                seriesLines: false,
              },
            ],
          }),
        ),
      ),
    ),
  );
  const imported = await createImporter([chartCapability])(native.pptx);
  assert.deepEqual(
    imported.report.diagnostics.filter((d) => d.disposition === "omitted"),
    [],
  );
  const rebuilt = await emit(await resolve(imported.document));
  for (const pptx of [native.pptx, rebuilt.pptx]) {
    const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
    assert.match(xml, /<c:dPt><c:idx val="3"\/><c:explosion val="9"\/>/);
    assert.match(
      xml,
      /<c:dPt><c:idx val="4"\/><c:spPr><a:solidFill><a:srgbClr val="BD3578"/,
    );
    assert.match(
      xml,
      /<c:dLbl><c:idx val="4"\/><c:tx>.*?Long tail.*?<c:dLblPos val="ctr"/s,
    );
    assert.match(xml, /<a:srgbClr val="115599"/);
    assert.doesNotMatch(xml, /<c:serLines\b/);
    assert.deepEqual((await validatePptx(pptx)).errors, []);
  }
});

it("stacks only the selected original points in the secondary plot, including strictly sub-threshold values", async () => {
  const variants = [
    [{ kind: "auto" }, ["#332211", "#443322"]],
    [{ kind: "position", count: 1 }, ["#443322"]],
    [{ kind: "value", threshold: 3 }, ["#221100", "#443322"]],
    [{ kind: "percent", threshold: 30 }, ["#221100", "#443322"]],
    [{ kind: "custom", indices: [2, 0] }, ["#110011", "#332211"]],
  ] as const;
  for (const [split, colors] of variants) {
    const result = await preview(
      deck({ width: 540, height: 260 }).append(
        slide({ id: "bars" }).append(
          chart({
            legend: false,
            style: { width: 540, height: 260 },
            groups: [
              {
                kind: "barOfPie",
                data,
                series: [
                  {
                    ...series[0],
                    points: {
                      0: { color: "#110011" },
                      1: { color: "#221100" },
                      2: { color: "#332211" },
                      3: { color: "#443322" },
                    },
                  },
                ],
                split,
                secondPlotSize: 65,
                gapWidth: 120,
                seriesLines: { color: "#904060" },
                summarySlice: { fill: "#345687", border: { color: "#126549" } },
              },
            ],
          }),
        ),
      ),
    );
    assert.deepEqual(result.pages[0]?.errors, []);
    const svg = result.pages[0]!.svg!;
    assert.deepEqual(
      [...svg.matchAll(/<rect [^>]*fill="(#[0-9A-F]+)"/g)]
        .map((m) => m[1])
        .filter((c) =>
          ["#110011", "#221100", "#332211", "#443322"].includes(c!),
        ),
      colors,
    );
    assert.equal(svg.match(/<line [^>]*stroke="#904060"/g)?.length, 2);
    assert.match(svg, /<path [^>]*fill="#345687"[^>]*stroke="#126549"/);
  }
});

it("keeps dual plots, original animation slots and workbook cells through both authoring and regenerated sources", async () => {
  const { roundtrip } = await runCapabilityScenario(ofPieScenario);
  assertOfPieFile(roundtrip.validation, roundtrip.pptx);
  for (const [i, kind] of (["pieOfPie", "barOfPie"] as const).entries())
    assertOfPiePaint(roundtrip.preview.pages[i]!.svg!, kind);
  const codegen = createCodegen(documentCapabilities);
  const result = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: ofPieScenario.id,
      originLabel: "roundtrip-imported",
      result: codegen(roundtrip.importedDocument, { target }),
      assertRebuilt: assertOfPieFile,
    })),
    [ofPieScenario.id],
    "roundtrip-imported",
  );
  assert.deepEqual(result, {
    typecheckedCaseCount: 2,
    relocatedRebuildCount: 2,
  });
});

it("imports an external composite bar with an aggregate no-outline style, standard auto split, and extra source series", async () => {
  const resolve = createResolver([chartCapability]);
  const template = await emit(
    await resolve(
      deck().append(
        slide({ id: "external" }).append(
          chart({ groups: [{ kind: "pie", data, series }] }),
        ),
      ),
    ),
  );
  const parts = unzipSync(template.pptx),
    path = "ppt/charts/chart1.xml";
  const xml = strFromU8(parts[path]!);
  const source = xml.match(/<c:ser>.*?<\/c:ser>/s)![0];
  const first = source.replace(
    "<c:cat>",
    '<c:dPt><c:idx val="4"/><c:spPr><a:solidFill><a:schemeClr val="accent5"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:cat>',
  );
  const external = `<c:ofPieChart><c:ofPieType val="bar"/>${first}${source}<c:splitType val="auto"/><c:serLines><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:serLines></c:ofPieChart>`;
  parts[path] = strToU8(
    xml.replace(/<c:pieChart>.*?<\/c:pieChart>/s, external),
  );
  const imported = await createImporter([chartCapability])(zipSync(parts));
  assert.ok(
    imported.report.diagnostics.some(
      (d) => d.code === "unsupported-mechanism" && d.localName === "ser",
    ),
  );
  const reopened = await emit(await resolve(imported.document));
  const result = strFromU8(unzipSync(reopened.pptx)[path]!);
  assert.match(result, /<c:ofPieType val="bar"\/>/);
  assert.equal(result.match(/<c:ser>/g)?.length, 1);
  assert.doesNotMatch(result, /<c:splitType|<c:serLines/);
  assert.match(
    result,
    /<c:dPt><c:idx val="4"\/><c:spPr><a:solidFill><a:schemeClr val="accent5"\/><\/a:solidFill><a:ln><a:noFill\/><\/a:ln>/,
  );
});

it("rebuilds external composite leader lines only when a retained label can display them", async () => {
  const value = '<c:showVal val="1"/>';
  const lines = '<c:showLeaderLines val="1"/>';
  const point = (index: number) =>
    `<c:dLbl><c:idx val="${index}"/>${value}</c:dLbl>`;
  const cases = [
    { group: '<c:showVal val="0"/>' + lines, series: "", visible: false },
    { group: "", series: lines, visible: false },
    { group: value + lines, series: "", visible: true },
    { group: lines, series: value, visible: true },
    { group: lines, series: point(3), visible: true },
    { group: "", series: point(4) + lines, visible: true },
  ];
  const resolve = createResolver([chartCapability]);
  const doc = deck().append(
    ...cases.map((_, i) =>
      slide({ id: `leader-lines-${i}` }).append(
        chart({
          groups: [{ kind: i % 2 ? "barOfPie" : "pieOfPie", data, series }],
        }),
      ),
    ),
  );
  const parts = unzipSync((await emit(await resolve(doc))).pptx);
  for (const [i, settings] of cases.entries()) {
    const part = `ppt/charts/chart${i + 1}.xml`;
    let xml = strFromU8(parts[part]!);
    if (settings.group)
      xml = xml.replace(
        "</c:ser>",
        `</c:ser><c:dLbls>${settings.group}</c:dLbls>`,
      );
    if (settings.series)
      xml = xml.replace(
        "<c:cat>",
        `<c:dLbls>${settings.series}</c:dLbls><c:cat>`,
      );
    parts[part] = strToU8(xml);
  }
  const { document } = await createImporter([chartCapability])(zipSync(parts));
  const codegen = createCodegen(documentCapabilities);
  const scenarioId = "external-composite-leader-lines";
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId,
      originLabel: "roundtrip-imported",
      result: codegen(document, { target }),
      assertRebuilt: (_, pptx) => {
        const rebuilt = unzipSync(pptx);
        for (const [i, settings] of cases.entries()) {
          const xml = strFromU8(rebuilt[`ppt/charts/chart${i + 1}.xml`]!);
          assert.equal(xml.includes(lines), settings.visible, `chart ${i + 1}`);
        }
      },
    })),
    [scenarioId],
    "roundtrip-imported",
  );
});

it("rejects invalid composite ranges, point indexes and incompatible axisless declarations at resolve", async () => {
  const resolve = createResolver([chartCapability]);
  const group = { kind: "barOfPie", data, series } as const;
  for (const [props, field] of [
    [{ groups: [{ ...group, secondPlotSize: 4 }] }, "groups.0.secondPlotSize"],
    [
      { groups: [{ ...group, secondPlotSize: 201 }] },
      "groups.0.secondPlotSize",
    ],
    [{ groups: [{ ...group, gapWidth: 501 }] }, "groups.0.gapWidth"],
    [
      { groups: [{ ...group, split: { kind: "percent", threshold: 101 } }] },
      "groups.0.split.threshold",
    ],
    [
      { groups: [{ ...group, split: { kind: "custom", indices: [0, 0] } }] },
      "groups.0.split.indices.1",
    ],
    [
      { groups: [{ ...group, split: { kind: "custom", indices: [4] } }] },
      "groups.0.split.indices.0",
    ],
    [
      {
        groups: [
          {
            ...group,
            series: [{ ...series[0], points: { 4: { color: "#BBBBBB" } } }],
          },
        ],
      },
      "groups.0.series.0.points.4",
    ],
    [
      { groups: [{ ...group, series: [series[0], series[0]] }] },
      "groups.0.series",
    ],
    [
      {
        groups: [group],
        axes: { category: { kind: "category" }, value: { kind: "value" } },
      },
      "axes",
    ],
    [{ groups: [group], displayBlanksAs: "span" }, "displayBlanksAs"],
    [{ groups: [group], dataTable: true }, "dataTable"],
    [
      { groups: [{ ...group, firstSliceAngle: 45 }] },
      "groups.0.firstSliceAngle",
    ],
    [
      { groups: [{ ...group, dataLabels: { leaderLines: true } }] },
      "groups.0.dataLabels.leaderLines",
    ],
  ] as const) {
    await assert.rejects(
      resolve(
        deck().append(slide({ id: "rejection" }).append(chart(props as never))),
      ),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.field, field);
        return true;
      },
    );
  }
});
