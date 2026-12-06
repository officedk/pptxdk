import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { font } from "@officedk/pptxdk";
import { type ChartProps } from "@officedk/pptxdk/react";
import { chart, deck, slide } from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Chart, Deck, Slide } from "../../../adapters.ts";

const jostFont = font("Jost*", [
  {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const style = {
  position: "absolute" as const,
  left: 12,
  top: 12,
  width: 190,
  height: 150,
  fontFamily: jostFont,
  fontSize: 10,
};

const emptyCategories = [] as const;
const emptyValues = [] as const;
const nullValues = [null, null, null] as const;
const zeroValues = [0, 0, 0] as const;

const charts: readonly ChartProps[] = [
  {
    id: "empty-category-column",
    legend: false,
    style,
    groups: [
      {
        kind: "column",
        data: { kind: "shared-categories", categories: emptyCategories },
        series: [{ name: "Empty", values: emptyValues }],
      },
    ],
  },
  {
    id: "all-null-line",
    legend: false,
    style,
    groups: [
      {
        kind: "line",
        data: { kind: "shared-categories", categories: ["A", "B", "C"] },
        series: [{ name: "Null", values: nullValues }],
      },
    ],
  },
  {
    id: "all-zero-column",
    legend: false,
    style,
    groups: [
      {
        kind: "column",
        data: { kind: "shared-categories", categories: ["A", "B", "C"] },
        series: [{ name: "Zero", values: zeroValues }],
      },
    ],
  },
  {
    id: "empty-xy-scatter",
    legend: false,
    style,
    groups: [
      {
        kind: "scatter",
        data: { kind: "xy" },
        series: [{ name: "Empty XY", x: [], y: [] }],
      },
    ],
  },
  {
    id: "empty-xy-bubble",
    legend: false,
    style,
    groups: [
      {
        kind: "bubble",
        data: { kind: "xy" },
        series: [{ name: "Empty Bubble", x: [], y: [], size: [] }],
      },
    ],
  },
  {
    id: "empty-shared-doughnut",
    legend: false,
    style,
    groups: [
      {
        kind: "doughnut",
        data: { kind: "shared-categories", categories: emptyCategories },
        series: [{ name: "Empty Ring", values: emptyValues }],
      },
    ],
  },
  {
    id: "empty-independent-doughnut",
    legend: false,
    style,
    groups: [
      {
        kind: "doughnut",
        data: { kind: "independent-categories" },
        series: [
          {
            name: "Empty Ring",
            categories: emptyCategories,
            values: emptyValues,
          },
        ],
      },
    ],
  },
  {
    id: "empty-pie",
    legend: false,
    style,
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: emptyCategories },
        series: [{ name: "Empty Pie", values: emptyValues }],
      },
    ],
  },
];

const columns = charts.slice(0, 4);
const rest = charts.slice(4);

export const chartEmptyDataScenario: CapabilityScenario = {
  id: "chart-empty-and-missing-data",
  capability: "chart",
  description:
    "Dual-author empty chart data: declared empty category and XY domains, all-null slots, all-zero values, and empty shared and independent doughnut rings stay distinct and editable.",
  visualCheckpoints: [
    "Page 1 shows empty column, all-null line, all-zero column, and empty scatter charts; page 2 shows empty bubble, shared and independent doughnut, and pie charts.",
  ],
  nativeCheckpoints: [
    "Open the workbook of each empty chart and confirm empty category ranges, null slots, zero values, and empty XY columns stay editable.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "empty-categories-xy" },
        ...columns.map((props) => createElement(Chart, props)),
      ),
      createElement(
        Slide,
        { id: "empty-bubble-rings" },
        ...rest.map((props) => createElement(Chart, props)),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "empty-categories-xy" }).append(
        ...columns.map((props) => chart(props)),
      ),
      slide({ id: "empty-bubble-rings" }).append(
        ...rest.map((props) => chart(props)),
      ),
    );
  },
  assert({ validation }) {
    assert.deepEqual(validation.errors, []);
    const evidence = validation.slides.flatMap((page) =>
      page.objects.map((object) => object.chart),
    );
    assert.equal(evidence.length, charts.length);

    assert.deepEqual(evidence[0]?.series[0]?.categories, []);
    assert.deepEqual(evidence[0]?.series[0]?.values, []);
    assert.deepEqual(evidence[0]?.embeddedWorkbook?.series[0]?.categories, []);
    assert.deepEqual(evidence[0]?.embeddedWorkbook?.series[0]?.values, []);

    assert.deepEqual(evidence[1]?.series[0]?.values, [null, null, null]);
    assert.deepEqual(evidence[2]?.series[0]?.values, [0, 0, 0]);
    assert.deepEqual(evidence[3]?.series[0]?.x, []);
    assert.deepEqual(evidence[3]?.series[0]?.y, []);
    assert.deepEqual(evidence[4]?.series[0]?.x, []);
    assert.deepEqual(evidence[4]?.series[0]?.y, []);
    assert.deepEqual(evidence[4]?.series[0]?.size, []);
    assert.deepEqual(evidence[5]?.series[0]?.categories, []);
    assert.deepEqual(evidence[5]?.series[0]?.values, []);
    assert.deepEqual(evidence[6]?.series[0]?.categories, []);
    assert.deepEqual(evidence[6]?.series[0]?.values, []);
    assert.deepEqual(evidence[7]?.series[0]?.categories, []);
    assert.deepEqual(evidence[7]?.series[0]?.values, []);
    for (const chartEvidence of evidence) {
      assert.deepEqual(
        chartEvidence?.embeddedWorkbook?.series.map((series) => ({
          values: series.values,
          categories: series.categories,
          x: series.x,
          y: series.y,
          size: series.size,
        })),
        chartEvidence?.series.map((series) => ({
          values: series.values,
          categories: series.categories,
          x: series.x,
          y: series.y,
          size: series.size,
        })),
      );
    }
  },
};
