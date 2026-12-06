import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  defineTheme,
  font,
  linearGradient,
  radialGradient,
} from "@officedk/pptxdk";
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
const bold = readFileSync(
  new URL("../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
);
const boldItalic = readFileSync(
  new URL("../../../assets/fonts/Jost-700-BoldItalic.ttf", import.meta.url),
);
const chartFont = font("Jost*", [
  { weight: 400, style: "normal", data: regular },
  { weight: 400, style: "italic", data: italic },
  { weight: 700, style: "normal", data: bold },
  { weight: 700, style: "italic", data: boldItalic },
]);

const chartDeckTheme = defineTheme({
  name: "Chart Vocabulary Theme",
  fonts: {
    major: chartFont,
    minor: chartFont,
    majorEastAsian: chartFont,
    minorEastAsian: chartFont,
  },
});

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

const chartsPerSlide = 6;

function slotFrame(slotIndex: number) {
  return {
    position: "absolute" as const,
    left: 24 + (slotIndex % 3) * 412,
    top: 24 + Math.floor(slotIndex / 3) * 340,
    width: 388,
    height: 312,
    fontSize: 9,
  };
}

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
  slotIndex: number,
  style: Record<string, unknown>,
  line: { color: string; dash?: (typeof dashes)[number] } = {
    color: "#0F172A",
  },
  fill?: unknown,
): ChartProps {
  return {
    id,
    style: slotFrame(slotIndex),
    groups: [stocks(style)],
    axes: axes(style),
    title: {
      text: "Title",
      style,
      border: line as never,
      ...(fill === undefined ? {} : { fill: fill as never }),
    },
    legend: {
      position: "right",
      style,
      entries: { "0": { style } },
      border: line as never,
    },
    dataTable: { showKeys: true, style, line: line as never },
    plotArea: {
      border: line as never,
      ...(fill === undefined ? {} : { fill: fill as never }),
    },
    themeOverride: {
      fonts: {
        major: chartFont,
        minor: chartFont,
        majorEastAsian: chartFont,
        minorEastAsian: chartFont,
      },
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

function buildAllCharts(): readonly ChartProps[] {
  const specs: ChartProps[] = [];
  const pushSpec = (
    factory: (slotIndex: number, index: number) => ChartProps,
  ) => {
    const index = specs.length;
    specs.push(factory(index % chartsPerSlide, index));
  };

  for (const style of chartTextVariants) {
    pushSpec((slot, index) => chartProps(`chart-text-${index}`, slot, style));
  }

  for (const color of authorSchemeColors) {
    for (const dash of dashes) {
      pushSpec((slot, index) =>
        chartProps(
          `chart-line-${index}`,
          slot,
          { color, textDecoration: "underline" },
          { color, dash },
        ),
      );
    }
  }

  for (const fill of [
    linearGradient(45, "#2563EB", "#7C3AED"),
    radialGradient("#F8FAFC", "#0F172A"),
  ]) {
    pushSpec((slot, index) =>
      chartProps(
        `chart-fill-${index}`,
        slot,
        { color: "#0F172A" },
        { color: "#0F172A", dash: "dash" },
        fill,
      ),
    );
  }

  pushSpec((slot, index) => ({
    ...chartProps(
      `chart-border-none-${index}`,
      slot,
      { color: "#0F172A" },
      { color: "#0F172A", dash: "solid" },
    ),
    title: { text: "Title", border: "none" },
    plotArea: { border: "none" },
    legend: false,
  }));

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

  pushSpec(
    (slot, index) =>
      ({
        id: `chart-dash-master-${index}`,
        style: slotFrame(slot),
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
      }) as unknown as ChartProps,
  );

  pushSpec(
    (slot, index) =>
      ({
        id: `chart-dash-stock-${index}`,
        style: slotFrame(slot),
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
      }) as unknown as ChartProps,
  );

  pushSpec(
    (slot, index) =>
      ({
        id: `chart-dash-scatter-${index}`,
        style: slotFrame(slot),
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
      }) as unknown as ChartProps,
  );

  pushSpec(
    (slot, index) =>
      ({
        id: `chart-dash-pie-${index}`,
        style: slotFrame(slot),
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
      }) as unknown as ChartProps,
  );

  return specs;
}

const allCharts = buildAllCharts();

function chunkSlides(): readonly (readonly ChartProps[])[] {
  const slides: ChartProps[][] = [];
  for (let offset = 0; offset < allCharts.length; offset += chartsPerSlide) {
    slides.push(allCharts.slice(offset, offset + chartsPerSlide));
  }
  return slides;
}

const chartSlides = chunkSlides();

function document() {
  const deckNode = deck({ width: 1280, height: 720, theme: chartDeckTheme });
  for (const [slideIndex, slideCharts] of chartSlides.entries()) {
    deckNode.append(
      slide({ id: `chart-vocabulary-${slideIndex}` }).append(
        ...slideCharts.map((props) => chart(props)),
      ),
    );
  }
  return deckNode;
}

function reactDocument() {
  return createElement(
    Deck,
    { width: 1280, height: 720, theme: chartDeckTheme },
    ...chartSlides.map((slideCharts, slideIndex) =>
      createElement(
        Slide,
        {
          key: `slide-${slideIndex}`,
          id: `chart-vocabulary-${slideIndex}`,
        },
        ...slideCharts.map((props) =>
          createElement(Chart, { key: props.id, ...props }),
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
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, chartSlides.length);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
    const chartObjects = validation.slides.flatMap((s) =>
      s.objects.filter((obj) => obj.kind === "chart"),
    );
    assert.equal(chartObjects.length, allCharts.length);
    const chartTypes = new Set(
      chartObjects.flatMap((obj) => obj.chart?.types ?? []),
    );
    for (const expectedType of [
      "stockChart",
      "lineChart",
      "scatterChart",
      "pieChart",
    ]) {
      assert.equal(
        chartTypes.has(expectedType),
        true,
        `missing ${expectedType}`,
      );
    }
  },
};
