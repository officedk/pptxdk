import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { font, linearGradient, radialGradient } from "@officedk/pptxdk";
import type { ChartProps } from "@officedk/pptxdk/react";
import { chart, deck, slide } from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import type { CapabilityScenario } from "../../acceptance-runner.ts";
import { Chart, Deck, Slide } from "../../adapters.ts";
import {
  authorSchemeColors,
  authorStyleVariants,
} from "../author-value-variants.ts";

const regular = readFileSync(
  new URL("../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
);
const italic = readFileSync(
  new URL("../../../assets/fonts/Jost-400-Italic.ttf", import.meta.url),
);
const chartFont = font("Jost*", [
  { weight: 400, style: "normal", data: regular },
  { weight: 400, style: "italic", data: italic },
]);

const chartTextKeys = new Set([
  "align",
  "color",
  "eastAsianFontFamily",
  "fontFamily",
  "fontSize",
  "fontStyle",
  "fontWeight",
  "lang",
  "letterSpacing",
  "lineHeight",
  "spacingAfter",
  "textDecoration",
  "textShadow",
  "textStroke",
  "textTransform",
  "verticalAlign",
]);

const chartTextVariants = authorStyleVariants
  .map((variant) =>
    Object.fromEntries(
      Object.entries(variant).filter(([key]) => chartTextKeys.has(key)),
    ),
  )
  .filter((variant) => Object.keys(variant).length > 0)
  .concat({ eastAsianFontFamily: chartFont }, { fontFamily: chartFont });

const dashes = [
  "solid",
  "dash",
  "dot",
  "dashDot",
  "longDash",
  "longDashDot",
  "longDashDotDot",
] as const;

const stocks = (style: Record<string, unknown>) => ({
  kind: "stock" as const,
  axes: { category: "cat", value: "value" },
  data: { kind: "shared-categories" as const, categories: ["A", "B"] },
  high: { name: "High", values: [10, 12], dataLabels: { style } },
  low: { name: "Low", values: [4, 5], dataLabels: { style } },
  close: { name: "Close", values: [8, 9], dataLabels: { style } },
});

const axes = (style: Record<string, unknown>) => ({
  cat: { kind: "category" as const, style },
  value: { kind: "value" as const, style },
});

function chartProps(
  id: string,
  index: number,
  style: Record<string, unknown>,
  line: { color: string; dash?: (typeof dashes)[number] } = {
    color: "#0F172A",
  },
  fill?: unknown,
): ChartProps {
  return {
    id,
    style: {
      position: "absolute",
      left: 4 + (index % 8) * 78,
      top: 4 + Math.floor(index / 8) * 44,
      width: 76,
      height: 42,
      fontSize: 6,
    },
    groups: [stocks(style)],
    axes: axes(style),
    title: {
      text: "Title",
      style,
      border: line as never,
      fill: fill as never,
    },
    legend: {
      position: "right",
      style,
      entries: { "0": { style } },
      border: line as never,
    },
    dataTable: { showKeys: true, style, line: line as never },
    plotArea: { border: line as never, fill: fill as never },
    themeOverride: {
      fonts: { major: chartFont, minor: chartFont },
      formatScheme: {
        effectStyles: authorSchemeColors.map((color) => ({
          shadow: { color, blur: 4, distance: 2, angle: 45 },
        })),
        fillStyles: [
          {
            kind: "gradient" as const,
            stops: [
              { position: 0, color: { color: "#2563EB" } },
              { position: 1, color: { color: "#7C3AED" } },
            ],
            linear: { angle: 90 },
          },
        ],
      },
    },
  };
}

function document() {
  const deckNode = deck({ width: 1280, height: 720 }).append(
    slide({ id: "chart-vocabulary" }),
  );
  const page = deckNode.children.at(-1) as ReturnType<typeof slide>;
  let index = 0;
  for (const style of chartTextVariants) {
    page.append(
      chart(
        chartProps(
          `chart-text-${index}`,
          index,
          style as Record<string, unknown>,
        ),
      ),
    );
    index += 1;
  }
  for (const color of authorSchemeColors) {
    for (const dash of dashes) {
      page.append(
        chart(
          chartProps(
            `chart-line-${index}`,
            index,
            { color, textDecoration: "underline" },
            { color, dash },
          ),
        ),
      );
      index += 1;
    }
  }
  for (const fill of [
    linearGradient(45, "#2563EB", "#7C3AED"),
    radialGradient("#F8FAFC", "#0F172A"),
  ]) {
    page.append(
      chart(
        chartProps(
          `chart-fill-${index}`,
          index,
          { color: "#0F172A" },
          { color: "#0F172A", dash: "dash" },
          fill,
        ),
      ),
    );
    index += 1;
  }
  page.append(
    chart({
      ...chartProps(
        `chart-border-none-${index}`,
        index,
        { color: "#0F172A" },
        { color: "#0F172A", dash: "solid" },
      ),
      title: { text: "Title", border: "none" },
      plotArea: { border: "none" },
      legend: false,
    }),
  );
  const dash = { color: "#0F172A", dash: "dashDot" as const };
  const dashFrame = {
    line: dash,
    gridlines: dash,
    minorGridlines: dash,
  };
  const frameChrome = {
    title: { text: "Dash", border: dash },
    legend: { position: "right" as const, border: dash },
    plotArea: { border: dash },
    dataTable: { showKeys: true, line: dash },
  };
  const seriesDash = {
    name: "S",
    values: [1, 2],
    line: dash,
    marker: { symbol: "circle" as const, line: dash },
    points: { "0": { line: dash, marker: { line: dash } } },
    errorBars: { type: "standardError", line: dash },
    trendlines: [{ type: "linear" as const, line: dash }],
  };
  const dashMasterChart = {
    id: `chart-dash-master-${index}`,
    style: {
      position: "absolute",
      left: 4 + (index % 8) * 78,
      top: 4 + Math.floor(index / 8) * 44,
      width: 76,
      height: 42,
      fontSize: 6,
    },
    axes: {
      cat: { kind: "category", style: {}, ...dashFrame },
      value: { kind: "value", style: {}, ...dashFrame },
    },
    ...frameChrome,
    groups: [
      {
        kind: "line",
        axes: { category: "cat", value: "value" },
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [seriesDash],
        dropLines: dash,
        hiLowLines: dash,
        upDownBars: { up: { border: dash }, down: { border: dash } },
      },
    ],
  } as unknown as ChartProps;
  page.append(chart(dashMasterChart));
  const dashStockChart = {
    id: `chart-dash-stock-${index}`,
    style: {
      position: "absolute",
      left: 4,
      top: 60,
      width: 160,
      height: 80,
      fontSize: 6,
    },
    axes: {
      cat: { kind: "category", style: {}, ...dashFrame },
      value: { kind: "value", style: {}, ...dashFrame },
    },
    ...frameChrome,
    groups: [
      {
        kind: "stock",
        axes: { category: "cat", value: "value" },
        data: { kind: "shared-categories", categories: ["A", "B"] },
        high: {
          name: "High",
          values: [10, 12],
          marker: { line: dash },
          points: { "0": { marker: { line: dash } } },
        },
        low: {
          name: "Low",
          values: [4, 5],
          marker: { line: dash },
          points: { "0": { marker: { line: dash } } },
        },
        close: {
          name: "Close",
          values: [8, 9],
          marker: { line: dash },
          points: { "0": { marker: { line: dash } } },
        },
        open: {
          name: "Open",
          values: [9, 10],
          marker: { line: dash },
          points: { "0": { marker: { line: dash } } },
        },
      },
    ],
  } as unknown as ChartProps;
  page.append(chart(dashStockChart));
  const dashScatterChart = {
    id: `chart-dash-scatter-${index}`,
    style: {
      position: "absolute",
      left: 130,
      top: 150,
      width: 120,
      height: 60,
      fontSize: 6,
    },
    ...frameChrome,
    dataTable: undefined,
    groups: [
      {
        kind: "scatter",
        line: "straight",
        data: { kind: "xy" },
        series: [
          {
            name: "Scatter",
            x: [1, 2],
            y: [2, 1],
            line: dash,
            errorBars: {
              x: { type: "standardError", line: dash },
              y: { type: "standardError", line: dash },
            },
          },
        ],
      },
    ],
  } as unknown as ChartProps;
  page.append(chart(dashScatterChart));
  const dashPieChart = {
    id: `chart-dash-pie-${index}`,
    style: {
      position: "absolute",
      left: 180,
      top: 60,
      width: 160,
      height: 80,
      fontSize: 6,
    },
    ...frameChrome,
    dataTable: undefined,
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [
          {
            name: "Share",
            values: [40, 60],
          },
        ],
      },
    ],
  } as unknown as ChartProps;
  page.append(chart(dashPieChart));
  return deckNode;
}

function reactDocument() {
  return createElement(
    Deck,
    { width: 1280, height: 720 },
    createElement(
      Slide,
      { id: "chart-vocabulary" },
      ...chartTextVariants.map((style, index) =>
        createElement(Chart, {
          key: `text-${index}`,
          ...chartProps(
            `chart-text-${index}`,
            index,
            style as Record<string, unknown>,
          ),
        }),
      ),
      ...authorSchemeColors.flatMap((color, colorIndex) =>
        dashes.map((dash, dashIndex) =>
          createElement(Chart, {
            key: `line-${color}-${dash}`,
            ...chartProps(
              `chart-line-${colorIndex * dashes.length + dashIndex}`,
              chartTextVariants.length + colorIndex * dashes.length + dashIndex,
              { color, textDecoration: "underline" },
              { color, dash },
            ),
          }),
        ),
      ),
    ),
  );
}

export const chartNestedVocabularyScenario: CapabilityScenario = {
  id: "chart-nested-vocabulary",
  capability: "chart",
  description:
    "Chart title, legend, data table, axis, data-label, border, fill, and themeOverride text vocabulary.",
  visualCheckpoints: ["Chart vocabulary pages render without errors."],
  nativeCheckpoints: [
    "Every nested chart text and frame style remains editable.",
  ],
  jsx: reactDocument,
  document,
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
  },
};
