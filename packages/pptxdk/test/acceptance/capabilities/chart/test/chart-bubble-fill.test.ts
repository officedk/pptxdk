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
const whiteScreen =
  /<a:fillOverlay blend="screen"><a:solidFill><a:srgbClr val="FFFFFF"\/><\/a:solidFill><\/a:fillOverlay>/u;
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

it("masks only visible negative bubbles with transparent fills and keeps their declarations editable", async () => {
  const pptx = (await build(bubbleDoc(samples))).pptx;
  function checkNative(bytes: Uint8Array) {
    const points = pointXml(xmlOf(bytes));
    assert.deepEqual([...points.keys()], [1, 2, 3, 4, 5, 6, 11]);
    assert.deepEqual(
      [...points]
        .filter(([, shape]) => whiteScreen.test(shape))
        .map(([i]) => i),
      [1, 3, 6, 11],
    );
    assert.match(points.get(2)!, /<a:gradFill/u);
    assert.match(points.get(2)!, /val="CC1133"/u);
    assert.match(points.get(3)!, /val="phClr"/u);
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
  assert.match(revised.get(2)!, /<a:path /u);
  assert.doesNotMatch(revised.get(3)!, whiteScreen);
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
  for (const modified of [
    xml.replace('blend="screen"', 'blend="mult"'),
    xml.replace("</a:fillOverlay>", '</a:fillOverlay><a:blur rad="12700"/>'),
    xml.replace('path="circle"', 'path="rect"'),
    xml.replace('<a:srgbClr val="000000"/>', '<a:srgbClr val="001122"/>'),
    xml.replace(
      '<a:srgbClr val="440011"/>',
      '<a:srgbClr val="440011"><a:alpha val="50000"/></a:srgbClr>',
    ),
  ]) {
    assert.notEqual(modified, xml);
    parts[path] = strToU8(modified);
    const imported = await importPptx(zipSync(parts));
    assert.ok(
      imported.report.diagnostics.some(
        (d) =>
          d.code === "unconsumed-xml" &&
          d.location.xpath?.endsWith("/c:ser/c:spPr/a:effectLst"),
      ),
    );
    const color = firstSeries(imported.document).color;
    assert.ok(color === "#000000" || color === "#001122");
  }
});

it("leaves literal no-fill and nonstandard overlays in external point diagnostics", async () => {
  const parts = unzipSync((await build(bubbleDoc(samples))).pptx);
  const original = strFromU8(parts[path]!);
  const filled =
    '<a:solidFill><a:schemeClr val="phClr"><a:alpha val="0"/></a:schemeClr></a:solidFill>';
  assert.ok(original.includes(filled));
  parts[path] = strToU8(original.replace(filled, "<a:noFill/>"));
  const imported = await importPptx(zipSync(parts));
  assert.equal(firstSeries(imported.document).points?.[3]?.color, "none");
  assert.ok(
    imported.report.diagnostics.some(
      (d) =>
        d.code === "unconsumed-xml" &&
        d.location.xpath?.endsWith("/c:dPt[3]/c:spPr/a:effectLst"),
    ),
  );
});

it("retains the chart accent on a point with only an explicit stroke", async () => {
  const series: BubbleChartSeries = {
    name: "Points",
    x: [1, 2],
    y: [1, 2],
    size: [4, 4],
    points: { 1: { line: red } },
  };
  for (const varyColors of [false, true]) {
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
              ],
            }),
          ),
        ),
      )
    ).pptx;
    const point = pointXml(xmlOf(bytes)).get(1)!;
    assert.ok(
      point.includes(
        `<a:solidFill><a:schemeClr val="${varyColors ? "accent2" : "accent1"}"/></a:solidFill>`,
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
