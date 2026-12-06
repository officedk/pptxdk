import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { fade } from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { chart, deck, slide } from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Chart, Deck, Slide } from "../../../adapters.ts";

const style = {
  position: "absolute",
  left: 5,
  top: 5,
  width: 600,
  height: 390,
  fontFamily: font("Jost*", [
    {
      data: readFileSync(
        new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
  ]),
  fontSize: 12,
} as const;
const prices = {
  kind: "stock",
  close: { name: "Close", values: [13, null, 11, 12] },
  low: { name: "Low", values: [10, null, 9, 12] },
  high: { name: "High", values: [16, null, 15, 12] },
  hiLowLines: { color: "#74265C" },
} as const;
const categoryPrices = {
  id: "hlc",
  legend: false,
  groups: [
    {
      ...prices,
      data: {
        kind: "shared-categories",
        categories: ["Mon", "Tue", "Wed", "Thu"],
      },
      close: {
        ...prices.close,
        marker: { symbol: "dot", size: 7, fill: "#8D541D" },
      },
    },
  ],
  style,
} as const;
const dates = {
  kind: "date-categories",
  dates: ["2024-06-03", "2024-06-04", "2024-06-06", "2024-06-10"],
} as const;
const priceAxes = { category: "trading", value: "price" } as const;
const financial = {
  id: "financial",
  style,
  enter: fade({ by: "series", duration: 100 }),
  legend: "top",
  axes: {
    days: { kind: "date", position: "bottom", numberFormat: "mm-dd" },
    volume: { kind: "value", position: "left", min: 0, max: 100 },
    trading: {
      kind: "date",
      position: "bottom",
      numberFormat: "mm-dd",
      tickLabelPosition: "none",
    },
    price: { kind: "value", position: "right", min: 8, max: 18 },
  },
  groups: [
    {
      kind: "column",
      axes: { category: "days", value: "volume" },
      data: dates,
      series: [{ name: "Volume", values: [50, 0, 75, 33], color: "#B3C5CD" }],
    },
    {
      ...prices,
      data: dates,
      axes: priceAxes,
      open: { name: "Open", values: [11, null, 14, 12] },
      dropLines: { color: "#936E32" },
      upDownBars: {
        gapWidth: 100,
        up: { fill: "#30875B", border: { color: "#205F42" } },
        down: { fill: "#C34746", border: { color: "#A03030" } },
      },
    },
    {
      kind: "line",
      axes: priceAxes,
      data: dates,
      series: [
        {
          name: "Average",
          values: [12, null, 12, 12],
          line: { color: "#2D6398" },
        },
      ],
    },
  ],
  dataTable: true,
} as const;

export const stockScenario: CapabilityScenario = {
  id: "chart-stock-financial-combo",
  capability: "chart",
  description:
    "An editable HLC chart and a volume, OHLC and moving-average chart with separate price and volume scales.",
  visualCheckpoints: [
    "Page 1 has high-low lines and closing ticks. Page 2 has rising, falling and flat prices, an empty trading day, volume bars, an average line and a data table.",
  ],
  nativeCheckpoints: [
    "Open each chart's workbook. Check the trading-day rows, price columns, series build, and the separate price and volume axes after editing and reopening.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx: () => (
    <Deck width={610} height={400}>
      <Slide id="daily">
        <Chart {...categoryPrices} />
      </Slide>
      <Slide id="trading">
        <Chart {...financial} />
      </Slide>
    </Deck>
  ),
  document: () =>
    deck({ width: 610, height: 400 }).append(
      slide({ id: "daily" }).append(chart(categoryPrices)),
      slide({ id: "trading" }).append(chart(financial)),
    ),
  assert({ validation }) {
    assert.deepEqual(validation.errors, []);
    assert.deepEqual(validation.slides[0]?.objects[0]?.chart?.types, [
      "stockChart",
    ]);
    const combo = validation.slides[1]?.objects[0]?.chart;
    assert.deepEqual(combo?.types, ["barChart", "stockChart", "lineChart"]);
    assert.deepEqual(
      combo.series.map((series) => series.name),
      ["Volume", "Open", "High", "Low", "Close", "Average"],
    );
    assert.deepEqual(
      combo.groups.map((group) => group.seriesIndices),
      [[0], [1, 2, 3, 4], [5]],
    );
    assert.deepEqual(combo.groups[1]?.axisIds, combo.groups[2]?.axisIds);
    assert.equal(
      new Set(combo.groups.flatMap((group) => group.axisIds)).size,
      4,
    );
    assert.deepEqual(
      combo.embeddedWorkbook?.series.map((series) => series.values),
      [
        [50, 0, 75, 33],
        [11, null, 14, 12],
        [16, null, 15, 12],
        [10, null, 9, 12],
        [13, null, 11, 12],
        [12, null, 12, 12],
      ],
    );
  },
};
export function assertStockFile(pptx: Uint8Array) {
  const files = unzipSync(pptx);
  const chart = strFromU8(files["ppt/charts/chart2.xml"]!);
  assert.equal(chart.match(/<c:dateAx>/gu)?.length, 2);
  assert.match(
    chart,
    /<c:stockChart>.*?<c:dropLines>.*?<c:hiLowLines>.*?<c:upDownBars><c:gapWidth val="100"\/>/su,
  );
  assert.match(chart, /<c:dTable>/u);
  const animation = strFromU8(files["ppt/slides/slide2.xml"]!);
  const effects = [
    ...animation.matchAll(/<p:animEffect\b[^>]*>(.*?)<\/p:animEffect>/gsu),
  ];
  const animatedSeries = effects.flatMap((effect) => {
    const index = effect[1]!.match(/seriesIdx="(\d+)"/u)?.[1];
    return index === undefined ? [] : [Number(index)];
  });
  assert.deepEqual(animatedSeries, [0, 1, 2, 3, 4, 5]);
}

export function assertStockPaint(hlc: string, combo: string) {
  assert.equal(hlc.match(/<path [^>]*stroke="#74265C"/giu)?.length, 3);
  assert.equal(hlc.match(/<rect [^>]*fill="#8D541D"/giu)?.length, 3);
  for (const color of ["#B3C5CD", "#2D6398", "#936E32", "#30875B", "#C34746"])
    assert.ok(combo.includes(color), color);
  assert.equal(combo.match(/<rect [^>]*fill="#30875B"/giu)?.length, 1);
  assert.equal(combo.match(/<rect [^>]*fill="#C34746"/giu)?.length, 1);
  assert.equal(combo.match(/<path [^>]*h[^>]*stroke="#A03030"/giu)?.length, 1);
  const days = [
    ...combo.matchAll(
      /<path d="M([\d.]+) [^"]*V[^"]*" fill="none" stroke="#74265C"/giu,
    ),
  ].map((m) => Number(m[1]));
  assert.equal(days.length, 3);
  assert.ok(
    Math.abs((days[1]! - days[0]!) / (days[2]! - days[1]!) - 3 / 4) < 1e-6,
  );
}
