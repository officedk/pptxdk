import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { preview } from "@officedk/pptxdk";
import { previewPng } from "@officedk/pptxdk/node";
import { font } from "@officedk/pptxdk/vanilla";
import { documentCapabilities } from "@pptxdk/core";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import {
  createResolver,
  createImporter,
  createCodegen,
  emit,
} from "@pptxdk/core/stages";
import { decodePng } from "@pptxdk/preview/png";
import { strFromU8, unzipSync } from "fflate";
import { it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";
import {
  assertRadarFile,
  assertRadarPaint,
  radarScenario,
} from "./radar-scenario.tsx";

const data = {
  kind: "shared-categories",
  categories: ["North", "East", "South", "West"],
} as const;
const series = [{ name: "Base", values: [2, 4, 3, 1] }] as const;

it("emits radar styles over one editable category and value axis pair", async () => {
  const groups = [
    { kind: "radar", filled: true, data, series },
    { kind: "radar", markers: true, data, series },
    { kind: "radar", data, series },
  ] as const;
  const resolve = createResolver([chartCapability]);
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "radar" }).append(
      chart({ groups, style: { width: 360, height: 280 } }),
    ),
  );
  const result = await emit(await resolve(doc));
  const xml = strFromU8(unzipSync(result.pptx)["ppt/charts/chart1.xml"]!);
  assert.deepEqual(
    [...xml.matchAll(/<c:radarStyle val="([^"]+)"/g)].map((m) => m[1]),
    ["filled", "marker", "standard"],
  );
  assert.equal(xml.match(/<c:catAx>/g)?.length, 1);
  assert.equal(xml.match(/<c:valAx>/g)?.length, 1);
  const imported = await createImporter([chartCapability])(result.pptx);
  assert.deepEqual(
    imported.report.diagnostics.filter((d) => d.disposition === "omitted"),
    [],
  );
  const reopened = await emit(await resolve(imported.document));
  const restoredXml = strFromU8(
    unzipSync(reopened.pptx)["ppt/charts/chart1.xml"]!,
  );
  assert.deepEqual(
    [...restoredXml.matchAll(/<c:radarStyle val="([^"]+)"/g)].map((m) => m[1]),
    ["filled", "marker", "standard"],
  );
});

it("paints a radial grid once under both groups and preserves the editable workbook on import", async () => {
  const { runs, roundtrip } = await runCapabilityScenario(radarScenario);
  for (const run of [...runs, roundtrip]) {
    assertRadarFile(run.pptx);
    assertRadarPaint(run.preview.pages[0]!.svg!);
  }
  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: radarScenario.id,
      originLabel: "roundtrip-imported",
      result: codegen(roundtrip.importedDocument, { target }),
      assertRebuilt(_validation, pptx) {
        assertRadarFile(pptx);
      },
    })),
    [radarScenario.id],
    "roundtrip-imported",
  );
  assert.deepEqual(batch, {
    typecheckedCaseCount: 2,
    relocatedRebuildCount: 2,
  });
});

it("rejects incompatible polar axes and series declarations at resolve", async () => {
  const resolve = createResolver([chartCapability]);
  const group = { kind: "radar", data, series } as const;
  const axes = {
    category: { kind: "category" },
    value: { kind: "value" },
  } as const;
  for (const invalid of [
    { axes, groups: [group, { ...group, kind: "line" }] },
    {
      axes: { ...axes, value: { kind: "value", position: "left" } },
      groups: [group],
    },
    {
      axes: { ...axes, category: { kind: "category", crosses: "min" } },
      groups: [group],
    },
    {
      axes: { ...axes, value: { kind: "value", crossesAt: 2 } },
      groups: [group],
    },
    {
      axes: { ...axes, value: { kind: "value", crossBetween: "between" } },
      groups: [group],
    },
    { groups: [group], displayBlanksAs: "span" },
    { groups: [group], dataTable: true },
    { groups: [{ ...group, filled: true, markers: false }] },
    {
      groups: [
        { ...group, filled: true, series: [{ ...series[0], marker: false }] },
      ],
    },
    {
      groups: [
        {
          ...group,
          filled: true,
          series: [{ ...series[0], points: { 0: { marker: true } } }],
        },
      ],
    },
    ...["smooth", "trendlines", "errorBars"].map((key) => ({
      groups: [{ ...group, series: [{ ...series[0], [key]: true }] }],
    })),
  ]) {
    const doc = deck({ width: 480, height: 320 }).append(
      slide({ id: "radar" }).append(chart(invalid as never)),
    );
    await assert.rejects(resolve(doc), { name: "BuildError" });
  }
});

function countPinkPixels(pngBytes: Uint8Array): number {
  const png = decodePng(pngBytes);
  let count = 0;
  for (let i = 0; i < png.data.length; i += 4) {
    const r = png.data[i]!;
    const g = png.data[i + 1]!;
    const b = png.data[i + 2]!;
    if (r >= 200 && g <= 60 && b >= 90 && b <= 150) count += 1;
  }
  return count;
}

it("renders explicit point line overrides on non-filled radar regardless of varyColors and keeps un-overridden radar as one closed path", async () => {
  const textFont = font("Jost*", [
    {
      data: readFileSync(
        new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
  ]);
  const triData = {
    kind: "shared-categories",
    categories: ["A", "B", "C"],
  } as const;
  const axes = {
    category: { kind: "category" },
    value: { kind: "value", min: 0, max: 5 },
  } as const;

  const doc = deck({ width: 460, height: 480 });
  const cases: {
    readonly label: string;
    readonly markers: boolean;
    readonly varyColors: boolean | undefined;
    readonly pointIndex: 0 | 2 | undefined;
  }[] = [
    {
      label: "standard varyColors=false points[2]",
      markers: false,
      varyColors: false,
      pointIndex: 2,
    },
    {
      label: "standard varyColors=undefined points[2]",
      markers: false,
      varyColors: undefined,
      pointIndex: 2,
    },
    {
      label: "standard varyColors=true points[2]",
      markers: false,
      varyColors: true,
      pointIndex: 2,
    },
    {
      label: "marker varyColors=false points[2]",
      markers: true,
      varyColors: false,
      pointIndex: 2,
    },
    {
      label: "marker varyColors=undefined points[2]",
      markers: true,
      varyColors: undefined,
      pointIndex: 2,
    },
    {
      label: "marker varyColors=true points[2]",
      markers: true,
      varyColors: true,
      pointIndex: 2,
    },
    {
      label: "standard varyColors=false closing edge points[0]",
      markers: false,
      varyColors: false,
      pointIndex: 0,
    },
    {
      label: "standard un-overridden",
      markers: false,
      varyColors: false,
      pointIndex: undefined,
    },
    {
      label: "marker un-overridden",
      markers: true,
      varyColors: undefined,
      pointIndex: undefined,
    },
  ];

  for (const [idx, item] of cases.entries()) {
    doc.append(
      slide({ id: `case-${idx}` }).append(
        chart({
          legend: false,
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 425,
            height: 448,
            fontFamily: textFont,
          },
          axes,
          groups: [
            {
              kind: "radar",
              markers: item.markers,
              ...(item.varyColors === undefined
                ? {}
                : { varyColors: item.varyColors }),
              data: triData,
              series: [
                {
                  name: "R",
                  values: [2, 4, 3],
                  line: { color: "#215289", width: 3 },
                  ...(item.pointIndex === undefined
                    ? {}
                    : {
                        points: {
                          [item.pointIndex]: {
                            line: { color: "#E91B75", width: 6 },
                          },
                        },
                      }),
                },
              ],
            },
          ],
        }),
      ),
    );
  }

  const rendered = await preview(doc);
  const renderedPng = await previewPng(doc);
  for (const [idx, item] of cases.entries()) {
    const page = rendered.pages[idx]!;
    const pngPage = renderedPng.pages[idx]!;
    assert.deepEqual(page.errors, [], item.label);
    assert.deepEqual(pngPage.errors, [], item.label);
    const svg = page.svg!;
    assert.equal(pngPage.svg, svg, item.label);
    assert.ok(pngPage.png !== undefined, item.label);
    if (item.pointIndex !== undefined) {
      const pinkEdges = [
        ...svg.matchAll(
          /<path d="M[^"]+L[^"]+" fill="none" stroke="#E91B75" stroke-opacity="1" stroke-width="6"/giu,
        ),
      ];
      const baseEdges = [
        ...svg.matchAll(
          /<path d="M[^"]+L[^"]+" fill="none" stroke="#215289" stroke-opacity="1" stroke-width="3"/giu,
        ),
      ];
      assert.equal(pinkEdges.length, 1, `${item.label} pink edge count`);
      assert.equal(baseEdges.length, 2, `${item.label} base edge count`);
      assert.ok(
        countPinkPixels(pngPage.png) > 0,
        `${item.label} rendered PNG must contain pink pixels`,
      );
    } else {
      const closedPaths = [
        ...svg.matchAll(
          /<path d="M[^"]+Z" fill="none" fill-opacity="1" stroke="#215289" stroke-opacity="1" stroke-width="3"/giu,
        ),
      ];
      assert.equal(closedPaths.length, 1, `${item.label} single closed path`);
      assert.equal(
        [...svg.matchAll(/<path d="M[^"]+L[^"]+" fill="none" stroke="#/giu)]
          .length,
        0,
        `${item.label} must not split into per-edge paths`,
      );
      assert.equal(
        countPinkPixels(pngPage.png),
        0,
        `${item.label} has no pink pixels`,
      );
    }
  }
});
