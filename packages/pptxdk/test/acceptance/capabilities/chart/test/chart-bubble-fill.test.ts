import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import type {
  BubbleChartSeries,
  ChartNode,
  ChartProps,
} from "@pptxdk/core/capabilities/chart";
import {
  chart,
  deck,
  linearGradient,
  radialGradient,
  slide,
} from "@pptxdk/core/document";
import type { CommonContainer, CommonNode } from "@pptxdk/core/kernel";
import { createCodegen, createImporter } from "@pptxdk/core/stages";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";
import { build } from "../../../test-helpers.ts";

const gradient = linearGradient(
  35,
  { color: "accent2", alpha: 0.25 },
  "#1133BB",
);
const radial = radialGradient("#440011", "accent3");
const blue = { color: "#2244AA", width: 2 } as const;
const red = { color: "#CC1133", width: 1 } as const;
const samples: BubbleChartSeries = {
  name: "Mix",
  color: gradient,
  line: blue,
  x: [1, 2, 3, 4, 5, 6, 7, null, 9, 10, 11, 12],
  y: [2, 1, 2, 1, 2, 1, 2, 1, null, 1, 2, 1],
  size: [4, -4, 4, -4, 4, -4, -4, -4, -4, null, 0, -4],
  points: {
    1: { invertIfNegative: false },
    2: { line: red },
    3: { color: "none" },
    4: { color: "#FFFFFF" },
    5: { color: radial },
    6: { color: { color: "accent1", alpha: 0.45 } },
    11: { dataLabels: false },
  },
};
function bubbleDoc(series: BubbleChartSeries, showNegativeBubbles = true) {
  return deck({ width: 450, height: 300 }).append(
    slide({ id: "ink" }).append(
      chart({
        legend: false,
        groups: [
          {
            kind: "bubble",
            data: { kind: "xy" },
            showNegativeBubbles,
            series: [series],
          },
        ],
      }),
    ),
  );
}
const path = "ppt/charts/chart1.xml";
const xmlOf = (pptx: Uint8Array) => strFromU8(unzipSync(pptx)[path]!);
const pointXml = (xml: string) =>
  new Map(
    [...xml.matchAll(/<c:dPt><c:idx val="(\d+)"\/>(.*?)<\/c:dPt>/gu)].map(
      (m) => [Number(m[1]), m[2]!],
    ),
  );
const whiteBase =
  /<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"\/><\/a:solidFill>.*?<a:fillOverlay blend="screen">/u;
const importPptx = createImporter(documentCapabilities);
function firstSeries(document: CommonNode) {
  const page = (document as CommonContainer).children.find(
    (child) => "kind" in child && child.kind === "slide",
  ) as CommonContainer;
  const node = page.children.find(
    (child) => "kind" in child && child.kind === "chart",
  ) as ChartNode;
  const group = (node.props as unknown as ChartProps).groups[0]!;
  assert.equal(group.kind, "bubble");
  return group.series[0]!;
}

it("keeps positive fills editable and rebuilds the white base for visible negative sizes", async () => {
  const pptx = (await build(bubbleDoc(samples))).pptx;
  function checkNative(bytes: Uint8Array) {
    const points = pointXml(xmlOf(bytes));
    assert.deepEqual([...points.keys()], [1, 2, 3, 4, 5, 6, 11]);
    assert.deepEqual(
      [...points].filter(([, shape]) => whiteBase.test(shape)).map(([i]) => i),
      [1, 3, 5, 6, 11],
    );
    assert.match(points.get(2)!, /<a:gradFill/u);
    assert.match(points.get(2)!, /val="CC1133"/u);
    assert.match(points.get(3)!, /<a:fillOverlay blend="screen"><a:noFill\/>/u);
    assert.match(points.get(3)!, /val="2244AA"/u);
    assert.match(points.get(5)!, /<a:fillOverlay blend="screen"><a:gradFill/u);
  }
  checkNative(pptx);
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const actual = firstSeries(imported.document);
  for (const key of ["color", "line", "x", "y", "size", "points"] as const)
    assert.deepEqual(structuredClone(actual[key]), samples[key], key);
  const changed = {
    ...actual,
    color: radial,
    size: actual.size.map((v) => (v === null ? null : -v)),
  };
  const revised = pointXml(xmlOf((await build(bubbleDoc(changed))).pptx));
  assert.equal(revised.get(1)?.includes("fillOverlay"), false);
  assert.match(revised.get(2)!, whiteBase);
  assert.match(revised.get(2)!, /<a:path /u);
  assert.doesNotMatch(revised.get(3)!, whiteBase);
  assert.doesNotMatch(revised.get(4)!, /fillOverlay/u);
  assert.match(revised.get(4)!, /<a:srgbClr val="FFFFFF"\/>/u);
  const hidden = xmlOf((await build(bubbleDoc(samples, false))).pptx);
  assert.doesNotMatch(hidden, /fillOverlay/u);
  const generate = createCodegen(documentCapabilities);
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["react", "vanilla"] as const).map((target) => ({
      scenarioId: "bubble-mixed-fills",
      originLabel: "roundtrip-imported",
      result: generate(imported.document, { target }),
      assertRebuilt: (validation, bytes) => {
        assert.deepEqual(validation.errors, []);
        checkNative(bytes);
      },
    })),
    ["bubble-mixed-fills"],
    "roundtrip-imported",
  );
});

it("reports unrelated effects on external bubble shapes without folding them into the fill", async () => {
  const pptx = (await build(bubbleDoc({ ...samples, color: radial }))).pptx;
  const parts = unzipSync(pptx);
  const xml = xmlOf(pptx);
  const point = pointXml(xml).get(1)!;
  for (const [replacement, color] of [
    [point.replace('blend="screen"', 'blend="mult"'), "#FFFFFF"],
    [
      point.replace(
        "</a:fillOverlay>",
        '</a:fillOverlay><a:blur rad="12700"/>',
      ),
      "#FFFFFF",
    ],
    [point.replace('path="circle"', 'path="rect"'), "#FFFFFF"],
    [point.replace('val="FFFFFF"', 'val="001122"'), "#001122"],
    [
      point.replace(
        '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
        "<a:noFill/>",
      ),
      "none",
    ],
    [
      point.replace(
        /<a:gradFill.*?<\/a:gradFill>/u,
        '<a:solidFill><a:srgbClr val="447799"/></a:solidFill>',
      ),
      "#FFFFFF",
    ],
  ] as const) {
    assert.notEqual(replacement, point);
    parts[path] = strToU8(xml.replace(point, replacement));
    const imported = await importPptx(zipSync(parts));
    assert.ok(
      imported.report.diagnostics.some(
        (d) =>
          d.code === "unconsumed-xml" &&
          d.location.xpath?.endsWith("/c:dPt[1]/c:spPr/a:effectLst"),
      ),
    );
    assert.equal(firstSeries(imported.document).points?.[1]?.color, color);
  }
});

it("retains the chart accent on a point with only an explicit stroke", async () => {
  const series: BubbleChartSeries = {
    name: "Points",
    x: [1, 2],
    y: [1, 2],
    size: [4, 4],
    points: { 1: { line: red } },
  };
  for (const [varyColors, combined, expectedSlot] of [
    [false, false, "accent1"],
    [true, false, "accent2"],
    [true, true, "accent1"],
  ] as const) {
    const bytes = (
      await build(
        deck({ width: 400, height: 300 }).append(
          slide({ id: "accent" }).append(
            chart({
              groups: [
                {
                  kind: "bubble",
                  data: { kind: "xy" },
                  showNegativeBubbles: true,
                  varyColors,
                  series: [series],
                },
                ...(combined
                  ? ([
                      {
                        kind: "scatter",
                        data: { kind: "xy" },
                        series: [{ name: "Other", x: [1], y: [2] }],
                      },
                    ] as const)
                  : []),
              ],
            }),
          ),
        ),
      )
    ).pptx;
    const point = pointXml(xmlOf(bytes)).get(1)!;
    assert.ok(
      point.includes(
        `<a:solidFill><a:schemeClr val="${expectedSlot}"/></a:solidFill>`,
      ),
    );
    const imported = await importPptx(bytes);
    assert.deepEqual(imported.report.diagnostics, []);
    assert.deepEqual(
      structuredClone(firstSeries(imported.document).points),
      series.points,
    );
  }
});

it("keeps a visible accent outline on negative gradients with an automatic series stroke", async () => {
  const series: BubbleChartSeries = {
    name: "Automatic stroke",
    x: [1, 2],
    y: [2, 3],
    size: [4, -4],
    color: radial,
  };
  const bytes = (await build(bubbleDoc(series))).pptx;
  const negative = pointXml(xmlOf(bytes)).get(1)!;
  assert.match(negative, whiteBase);
  assert.match(
    negative,
    /<a:ln w="9525"><a:solidFill><a:schemeClr val="accent1"\/><\/a:solidFill><\/a:ln>/u,
  );
  const imported = await importPptx(bytes);
  assert.deepEqual(imported.report.diagnostics, []);
  assert.equal(firstSeries(imported.document).points, undefined);
});
