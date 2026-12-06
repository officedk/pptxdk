import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { CommonNode } from "@officedk/pptxdk";
import {
  defineSlideLayout,
  font,
  linearGradient,
  radialGradient,
} from "@officedk/pptxdk";
import { type ChartProps } from "@officedk/pptxdk/react";
import {
  chart,
  deck,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Chart } from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";
import {
  ofPieScenario,
  assertOfPieFile,
  assertOfPiePaint,
} from "./of-pie-scenario.tsx";
import {
  radarScenario,
  assertRadarFile,
  assertRadarPaint,
} from "./radar-scenario.tsx";
import {
  stockScenario,
  assertStockFile,
  assertStockPaint,
} from "./stock-scenario.tsx";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
  {
    weight: 700,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
    ),
  },
]);

const comboCategories = ["Q1", "Q1", "Q3"] as const;

const comboProps = {
  id: "combo-chart",
  title: "Revenue & Share",
  legend: "bottom" as const,
  style: {
    position: "absolute" as const,
    left: 20,
    top: 20,
    width: 600,
    height: 320,
    fontFamily: jostFont,
    fontSize: 11,
  },
  axes: {
    period: { kind: "category" as const, title: "Period" },
    amount: {
      kind: "value" as const,
      position: "left" as const,
      min: 0,
      max: 40,
    },
    share: {
      kind: "value" as const,
      position: "right" as const,
      min: 0,
      max: 1,
      numberFormat: "0%",
    },
  },
  groups: [
    {
      kind: "column" as const,
      varyColors: true,
      axes: { category: "period", value: "amount" },
      data: { kind: "shared-categories" as const, categories: comboCategories },
      series: [{ name: "Actual", values: [12, null, 28] }],
    },
    {
      kind: "line" as const,
      axes: { category: "period", value: "share" },
      data: { kind: "shared-categories" as const, categories: comboCategories },
      series: [{ name: "Share", values: [0.35, null, 0.85], smooth: true }],
    },
    {
      kind: "area" as const,
      axes: { category: "period", value: "amount" },
      data: { kind: "shared-categories" as const, categories: comboCategories },
      series: [{ name: "Baseline", values: [8, 16, 20] }],
    },
  ],
} as const;

export const chartComboRoundtripScenario: CapabilityScenario = {
  id: "mechanism-chart-combo-roundtrip",
  emitOptions: { embedFonts: "subset" },
  capability: "chart",
  description:
    "Multi-group combo chart (column + line + area) with primary/secondary axes and duplicate category labels.",
  visualCheckpoints: [
    "Combo chart paints column, line, and area series with left and right value axes.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain group series ownership, duplicate category order, and primary/secondary c:axId bindings.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "combo-slide" },
        createElement(Chart, comboProps),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "combo-slide" }).append(chart(comboProps)),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 1);
  },
};

const barProps = {
  id: "bar-dup",
  themeOverride: {
    colors: { accent2: "#246EA9" as const, accent4: "#23A176" as const },
  },
  legend: "bottom" as const,
  style: {
    position: "absolute" as const,
    left: 20,
    top: 20,
    width: 600,
    height: 320,
    fontFamily: jostFont,
    fontSize: 11,
  },
  groups: [
    {
      kind: "bar" as const,
      data: {
        kind: "shared-categories" as const,
        categories: ["North", "North", "South", "East"],
      },
      varyColors: true,
      series: [
        {
          name: "Units",
          values: [-4, -15, null, 8],
          invertIfNegative: true,
          points: { 1: { invertIfNegative: false } },
        },
      ],
    },
  ],
} as const;

const pieProps = {
  id: "pie-dup",
  legend: "right" as const,
  style: {
    position: "absolute" as const,
    left: 20,
    top: 20,
    width: 600,
    height: 320,
    fontFamily: jostFont,
    fontSize: 11,
  },
  groups: [
    {
      kind: "pie" as const,
      firstSliceAngle: 90,
      data: {
        kind: "shared-categories" as const,
        categories: ["Direct", "Partner", "Partner"],
      },
      varyColors: false,
      series: [
        {
          name: "Mix",
          values: [40, 35, 25],
          color: linearGradient(45, "#AC2357", "#107030"),
          points: {
            0: { color: radialGradient("#0011AA", "#FA0197") },
            1: { color: "none" as const },
          },
        },
      ],
      dataLabels: { value: true, percent: true, category: true },
    },
  ],
} as const;

const scatterProps = {
  id: "scatter-nulls",
  style: {
    position: "absolute" as const,
    left: 20,
    top: 20,
    width: 600,
    height: 320,
    fontFamily: jostFont,
    fontSize: 11,
  },
  groups: [
    {
      kind: "scatter" as const,
      line: "straight" as const,
      markers: true,
      varyColors: true,
      data: { kind: "xy" as const },
      series: [
        {
          name: "Observations",
          marker: {
            symbol: "auto" as const,
            fill: radialGradient("#10B771", "#0C324C"),
          },
          x: [1, null, 3, 4],
          y: [10, 20, null, 40],
        },
      ],
    },
  ],
} as const;

export const chartBarPieScatterRoundtripScenario: CapabilityScenario = {
  id: "mechanism-chart-bar-pie-scatter-roundtrip",
  emitOptions: { embedFonts: "subset" },
  capability: "chart",
  description:
    "Bar with inverted negative values and null/duplicate categories, Pie with duplicate categories, and Scatter with X/Y null slots.",
  visualCheckpoints: [
    "All three slides render distinct bar, pie, and scatter charts.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain barDir=bar, pie firstSliceAngle, and scatter X/Y null slot indices.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(Slide, { id: "bar-slide" }, createElement(Chart, barProps)),
      createElement(Slide, { id: "pie-slide" }, createElement(Chart, pieProps)),
      createElement(
        Slide,
        { id: "scatter-slide" },
        createElement(Chart, scatterProps),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "bar-slide" }).append(chart(barProps)),
      slide({ id: "pie-slide" }).append(chart(pieProps)),
      slide({ id: "scatter-slide" }).append(chart(scatterProps)),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 3);
  },
};

const sharedDoughnutProps = {
  id: "doughnut-shared",
  legend: "right" as const,
  style: {
    position: "absolute" as const,
    left: 20,
    top: 20,
    width: 600,
    height: 320,
    fontFamily: jostFont,
    fontSize: 11,
  },
  groups: [
    {
      kind: "doughnut" as const,
      holeSize: 55,
      data: {
        kind: "shared-categories" as const,
        categories: ["Direct", "Partner", "Partner"],
      },
      series: [
        { name: "Q1", values: [10, 20, 30] },
        { name: "Q2", values: [15, 25, 10] },
      ],
    },
  ],
} as const;

const independentDoughnutProps = {
  id: "doughnut-independent",
  legend: "right" as const,
  style: {
    position: "absolute" as const,
    left: 20,
    top: 20,
    width: 600,
    height: 320,
    fontFamily: jostFont,
    fontSize: 11,
  },
  groups: [
    {
      kind: "doughnut" as const,
      holeSize: 50,
      data: { kind: "independent-categories" as const },
      series: [
        {
          name: "Ring A",
          categories: ["Direct", "Partner", "Partner"],
          values: [30, 20, null],
        },
        {
          name: "Ring B",
          categories: ["Partner", "Direct"],
          values: [40, 10],
        },
      ],
      dataLabels: { value: true, category: true },
    },
  ],
} as const;

export const chartDoughnutRoundtripScenario: CapabilityScenario = {
  id: "mechanism-chart-doughnut-roundtrip",
  capability: "chart",
  description:
    "Shared-category and independent-category (c15:datalabelsRange) multi-ring doughnut roundtrip.",
  visualCheckpoints: [
    "Both shared-category and independent-category multi-ring doughnut charts paint cleanly.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX preserve shared vs independent doughnut categories and c15:datalabelsRange.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "doughnut-shared-slide" },
        createElement(Chart, sharedDoughnutProps),
      ),
      createElement(
        Slide,
        { id: "doughnut-independent-slide" },
        createElement(Chart, independentDoughnutProps),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "doughnut-shared-slide" }).append(chart(sharedDoughnutProps)),
      slide({ id: "doughnut-independent-slide" }).append(
        chart(independentDoughnutProps),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 2);
  },
};

function assertComboNative(
  validation: Parameters<
    ExhaustiveMechanismVerificationMap["chart-column"]["assertNative"]
  >[0]["validation"],
  stage: string,
): void {
  assert.equal(validation.errors.length, 0, `${stage} validation errors`);
  const ch = validation.slides[0]?.objects[0]?.chart;
  assert.ok(ch, `${stage} missing chart`);
  assert.deepEqual(ch.types, ["barChart", "lineChart", "areaChart"]);
  assert.equal(ch.axes.length, 3);
  assert.deepEqual(
    ch.axes.map(({ kind, position }) => ({ kind, position })),
    [
      { kind: "category", position: "bottom" },
      { kind: "value", position: "left" },
      { kind: "value", position: "right" },
    ],
  );
  assert.deepEqual(
    ch.groups.map(({ axisIds }) => axisIds),
    [
      [111111, 222222],
      [111111, 333333],
      [111111, 222222],
    ],
  );
  assert.deepEqual(
    ch.series.map(({ name, groupIndex, categories, values }) => ({
      name,
      groupIndex,
      categories,
      values,
    })),
    [
      {
        name: "Actual",
        groupIndex: 0,
        categories: ["Q1", "Q1", "Q3"],
        values: [12, null, 28],
      },
      {
        name: "Share",
        groupIndex: 1,
        categories: ["Q1", "Q1", "Q3"],
        values: [0.35, null, 0.85],
      },
      {
        name: "Baseline",
        groupIndex: 2,
        categories: ["Q1", "Q1", "Q3"],
        values: [8, 16, 20],
      },
    ],
  );
  assert.deepEqual(ch.embeddedWorkbook?.series, ch.series);
}

const chartHolderLayout = defineSlideLayout({
  id: "chart-holder-layout",
  name: "Chart Holder",
  placeholders: {
    plot: {
      type: "chart",
      idx: 12,
      style: {
        position: "absolute" as const,
        left: 50,
        top: 40,
        width: 320,
        height: 200,
      },
      name: "Chart Slot",
    },
  },
});

const chartHolderProps = {
  id: "ph-pie-chart",
  legend: "bottom" as const,
  style: { fontFamily: jostFont, fontSize: 11 },
  groups: [
    {
      kind: "pie" as const,
      data: {
        kind: "shared-categories" as const,
        categories: ["Direct", "Partner"],
      },
      series: [{ name: "Share", values: [60, 40] }],
    },
  ],
} as const;

export const chartPlaceholderRoundtripScenario: CapabilityScenario = {
  id: "mechanism-chart-placeholder-roundtrip",
  capability: "chart",
  description:
    "Dual-author chart-placeholder mechanism scenario verifying inherited bounds and <p:ph> binding roundtrip.",
  visualCheckpoints: [
    "Page 1 paints a pie chart inside inherited layout bounds (50, 40, 320x200) with zero diagnostics.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX retain <p:nvPr><p:ph type='chart' idx='12'/></p:nvPr> and <p:xfrm> matching layout bounds.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "chart-master", name: "Chart Master" },
        createElement(SlideLayout, { layout: chartHolderLayout }),
      ),
      createElement(Slide, {
        id: "chart-ph-slide",
        layout: chartHolderLayout,
        placeholders: {
          plot: createElement(Chart, chartHolderProps),
        },
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({ id: "chart-master", name: "Chart Master" }).append(
        slideLayout(chartHolderLayout),
      ),
      slide({
        id: "chart-ph-slide",
        layout: chartHolderLayout,
        placeholders: {
          plot: chart(chartHolderProps),
        },
      }),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 1);
  },
};

const presentationComboProps = {
  id: "pres-combo",
  title: {
    text: "Presentation Combo",
    overlay: true,
    layout: { left: 24, top: 8 },
    fill: "none" as const,
    border: { color: "#135724" as const },
    style: {
      fontSize: 16,
      fontWeight: "bold" as const,
      color: "#1D4ED8" as const,
      textDecoration: "underline" as const,
    },
  },
  legend: {
    position: "topRight" as const,
    overlay: true,
    layout: { left: 420, top: 16, width: 120 },
    fill: {
      type: "radial-gradient" as const,
      stops: [
        { position: 0, color: "#D3CAB4" as const },
        { position: 1, color: "#FFFFFF" as const },
      ],
    },
    border: "none" as const,
    entries: {
      1: { hidden: true },
      2: { style: { color: "#2E354A" as const, fontWeight: "bold" as const } },
    },
  },
  plotArea: {
    fill: {
      type: "linear-gradient" as const,
      angle: 45,
      stops: [
        { position: 0, color: "#CDBA98" as const },
        { position: 1, color: "#FFFFFF" as const },
      ],
    },
    border: { color: "#341861" as const, dash: "dashDot" as const },
  },
  displayBlanksAs: "gap" as const,
  style: {
    position: "absolute" as const,
    left: 16,
    top: 16,
    width: 608,
    height: 328,
    fontFamily: jostFont,
    fontSize: 11,
    color: "#0F172A" as const,
  },
  axes: {
    cat: {
      kind: "category" as const,
      position: "top" as const,
      reversed: true,
      majorTickMark: "out" as const,
      tickLabelPosition: "high" as const,
      title: { text: "Period", style: { color: "#334155" as const } },
      line: { color: "#475569" as const, width: 1.5, dash: "dashDot" as const },
    },
    val: {
      kind: "value" as const,
      position: "left" as const,
      reversed: true,
      min: 0,
      max: 100,
      majorUnit: 25,
      minorUnit: 5,
      numberFormat: "$#,##0",
      crosses: "min" as const,
      gridlines: { color: "#CBD5E1" as const, width: 1, dash: "dash" as const },
      minorGridlines: true,
      style: { fontSize: 10, color: "#334155" as const },
      title: "Amount",
    },
    cat2: { kind: "category" as const, visible: false },
    val2: {
      kind: "value" as const,
      position: "right" as const,
      min: 0,
      max: 50,
      crossesAt: 2,
      numberFormat: "0.0",
    },
  },
  groups: [
    {
      kind: "column" as const,
      axes: { category: "cat", value: "val" },
      gapWidth: 80,
      overlap: -15,
      data: {
        kind: "shared-categories" as const,
        categories: ["Q1", "Q2", "Q3", "Q4"],
      },
      dataLabels: {
        value: true,
        position: "outsideEnd" as const,
        numberFormat: "#,##0",
        style: {
          color: "#0F172A" as const,
          textDecoration: "underline" as const,
        },
      },
      series: [
        {
          name: "Primary",
          color: "#2563EB" as const,
          values: [20, 45, 65, 80],
          points: {
            1: {
              color: "#DC2626" as const,
              dataLabels: {
                style: { color: "#FFFFFF" as const },
                position: "insideEnd" as const,
              },
            },
            3: { dataLabels: false as const },
          },
          trendlines: [
            {
              type: "polynomial" as const,
              order: 2,
              intercept: 5,
              forward: 1,
              backward: 0.5,
              displayEquation: true,
              displayRSquared: true,
              line: {
                color: "#EF4444" as const,
                width: 2,
                dash: "dash" as const,
              },
            },
            {
              type: "linear" as const,
              name: "Outlook",
              label: {
                text: "Estimate",
                numberFormat: "0.00",
                style: {
                  fontFamily: jostFont,
                  fontWeight: 700 as const,
                  color: "#824726" as const,
                },
              },
              forward: 0.5,
              line: { color: "#9333EA" as const, width: 1.5 },
            },
          ],
          errorBars: {
            type: "fixed" as const,
            value: 4,
            include: "plus" as const,
            endCap: false,
            line: { color: "#111827" as const, width: 1.5 },
          },
        },
        {
          name: "Muted",
          color: "#94A3B8" as const,
          values: [15, 30, 40, 50],
          dataLabels: false as const,
        },
      ],
    },
    {
      kind: "line" as const,
      axes: { category: "cat2", value: "val2" },
      data: {
        kind: "shared-categories" as const,
        categories: ["Q1", "Q2", "Q3", "Q4"],
      },
      series: [
        {
          name: "Signal",
          color: "#10B981" as const,
          line: { width: 2, dash: "longDash" as const },
          smooth: true,
          marker: {
            symbol: "diamond" as const,
            size: 7,
            fill: "#10B981" as const,
            line: { color: "#064E3B" as const, width: 1 },
          },
          values: [10, 20, 30, 40],
          points: {
            2: {
              marker: {
                symbol: "triangle" as const,
                size: 10,
                fill: "#F59E0B" as const,
              },
            },
          },
          errorBars: {
            type: "percentage" as const,
            value: 10,
            include: "both" as const,
            line: {
              color: "#065F46" as const,
              width: 1,
              dash: "longDashDot" as const,
            },
          },
        },
      ],
    },
  ],
} as const;

const presentationScatterProps = {
  id: "pres-scatter",
  plotArea: { layout: { left: 48, top: 36, width: 220, height: 220 } },
  style: {
    position: "absolute" as const,
    left: 16,
    top: 16,
    width: 300,
    height: 300,
    fontFamily: jostFont,
    fontSize: 10,
  },
  axes: {
    x: { kind: "value" as const, min: 0, max: 10, crossesAt: 5 },
    y: {
      kind: "value" as const,
      min: -10,
      max: 10,
      crosses: "autoZero" as const,
    },
  },
  groups: [
    {
      kind: "scatter" as const,
      axes: { x: "x", y: "y" },
      data: { kind: "xy" as const },
      line: "straight" as const,
      markers: true,
      series: [
        {
          name: "XY",
          color: "#6366F1" as const,
          x: [1, 2, 4, 8],
          y: [2, 4, 6, 9],
          trendlines: [
            {
              type: "exponential" as const,
              displayEquation: true,
              label: {
                numberFormat: "0.000",
                style: {
                  fontFamily: jostFont,
                  fontWeight: "bold" as const,
                  color: "#11824B" as const,
                },
              },
              line: { color: "#EC4899" as const },
            },
            { type: "logarithmic" as const },
            { type: "power" as const },
            { type: "movingAverage" as const, period: 2 },
          ],
          errorBars: {
            x: {
              type: "custom" as const,
              include: "both" as const,
              plus: [0.5, 0.5, 0.5, 0.5],
              minus: [0.2, 0.2, 0.2, 0.2],
            },
            y: { type: "standardError" as const, include: "both" as const },
          },
        },
        {
          name: "Deviation",
          color: "#0EA5E9" as const,
          x: [2, 4, 6],
          y: [3, 5, 7],
          errorBars: {
            y: {
              type: "standardDeviation" as const,
              value: 1.5,
              include: "minus" as const,
            },
          },
        },
      ],
    },
  ],
} as const;

const presentationPieProps = {
  id: "pres-pie",
  style: {
    position: "absolute" as const,
    left: 324,
    top: 16,
    width: 300,
    height: 300,
    fontFamily: jostFont,
    fontSize: 10,
  },
  groups: [
    {
      kind: "pie" as const,
      firstSliceAngle: 45,
      data: {
        kind: "shared-categories" as const,
        categories: ["Alpha", "Beta", "Gamma"],
      },
      dataLabels: {
        value: true,
        percent: true,
        separator: " | ",
        position: "outsideEnd" as const,
        leaderLines: {
          color: "#1E293B" as const,
          width: 1.5,
          dash: "dot" as const,
        },
      },
      series: [
        {
          name: "Share",
          values: [50, 30, 20],
          points: {
            0: {
              color: "#2563EB" as const,
              explosion: 18,
              dataLabels: { style: { color: "#1E3A8A" as const } },
            },
          },
        },
      ],
    },
  ],
} as const;

export const chartPresentationRoundtripScenario: CapabilityScenario = {
  id: "mechanism-chart-presentation-roundtrip",
  capability: "chart",
  description:
    "3-level data labels (group/series/point + leaderLines), all 6 trendline types, all 5 error-bar modes + scatter XY, markers, point overrides, and c:layout vs c:manualLayout.",
  emitOptions: { embedFonts: "subset" },
  visualCheckpoints: [
    "Combo slide renders styled title, topRight legend, outsideEnd/insideEnd labels, polynomial/linear trendlines, error bars, and diamond/star markers.",
    "Scatter+Pie slide renders manual plotArea, exponential/log/power/moving-average trendlines, custom/SE/SD error bars, and pie leaderLines.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain label placement/format/colors, all 6 trendline types, all 5 error bar modes, markers/point explosions, and <c:layout/> vs <c:manualLayout>.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "pres-combo-slide" },
        createElement(Chart, presentationComboProps),
      ),
      createElement(
        Slide,
        { id: "pres-scatter-pie-slide" },
        createElement(Chart, presentationScatterProps),
        createElement(Chart, presentationPieProps),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "pres-combo-slide" }).append(chart(presentationComboProps)),
      slide({ id: "pres-scatter-pie-slide" }).append(
        chart(presentationScatterProps),
        chart(presentationPieProps),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 2);
  },
};

const bubbleProps = {
  id: "bubble-plot",
  style: { ...comboProps.style },
  legend: false,
  axes: { horizontal: { kind: "value" }, vertical: { kind: "value" } },
  groups: [
    {
      kind: "bubble",
      data: { kind: "xy" },
      axes: { x: "horizontal", y: "vertical" },
      bubbleScale: 125,
      sizeRepresents: "width",
      showNegativeBubbles: true,
      varyColors: true,
      series: [
        {
          name: "Population",
          x: [1, 2, 3, 4, null],
          y: [2, 4, 3, 6, 8],
          size: [1, -4, null, 9, 16],
          color: linearGradient(45, "#AC2357", "#107030"),
          invertIfNegative: true,
          points: { 3: { color: "#208954", invertIfNegative: false } },
          trendlines: [{ type: "linear", line: { color: "#643090" } }],
          errorBars: {
            x: { type: "fixed", value: 0.25, line: { color: "#219094" } },
            y: { type: "fixed", value: 0.5, line: { color: "#348E22" } },
          },
        },
      ],
    },
  ],
} as const;

export const bubbleScenario: CapabilityScenario = {
  id: "mechanism-chart-bubble-roundtrip",
  capability: "chart",
  description: "Bubble plot with signed sizes and XY analysis.",
  kind: "positive",
  emitOptions: { embedFonts: "subset" },
  visualCheckpoints: [
    "Positive bubbles retain their fills and negative sizes draw a white circle.",
  ],
  nativeCheckpoints: [
    "Three signed workbook vectors remain editable on two numeric axes.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "bubble-slide" },
        createElement(Chart, bubbleProps),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "bubble-slide" }).append(chart(bubbleProps)),
    );
  },
  assert({ validation }) {
    assert.deepEqual(validation.errors, []);
  },
  assertRelocatedRebuild(validation) {
    assert.deepEqual(validation.slides[0]?.objects[0]?.chart?.series[0]?.size, [
      1,
      -4,
      null,
      9,
      16,
    ]);
  },
};

const calendarProps = {
  style: { width: 600, height: 320, fontFamily: jostFont },
  legend: false,
  axes: {
    date: {
      kind: "date",
      baseUnit: "days",
      min: "2024-01-01",
      max: "2024-04-01",
      majorUnit: 1,
      majorTimeUnit: "months",
      minorUnit: 7,
      minorTimeUnit: "days",
      numberFormat: "mmm yy",
      style: { rotation: 30 },
    },
    value: {
      kind: "value",
      crossBetween: "midCategory",
      displayUnits: { unit: "thousands", title: "Thousands sold" },
    },
  },
  groups: [
    {
      kind: "line",
      axes: { category: "date", value: "value" },
      data: {
        kind: "date-categories",
        dates: ["2024-01-01", "2024-02-01", "2024-02-02"],
      },
      series: [
        {
          name: "Sales",
          values: [1000, 2000, 3000],
          marker: { symbol: "circle" },
        },
      ],
    },
  ],
} as const;

export const calendarScenario: CapabilityScenario = {
  id: "mechanism-chart-date-axis-roundtrip",
  emitOptions: { embedFonts: "subset" },
  capability: "chart",
  description:
    "Native calendar axis with monthly ticks and unequal observation intervals.",
  visualCheckpoints: [
    "January and February observations preserve their 31:1 spacing and rotated tick labels.",
  ],
  nativeCheckpoints: [
    "The native date axis, numeric categories, display unit label and month/day intervals survive reopening.",
  ],
  jsx: () =>
    createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "calendar" },
        createElement(Chart, calendarProps),
      ),
    ),
  document: () =>
    deck({ width: 640, height: 360 }).append(
      slide({ id: "calendar" }).append(chart(calendarProps)),
    ),
  assert({ validation }) {
    assert.deepEqual(validation.errors, []);
  },
};

const analysisAxes = { category: "period", value: "amount" } as const;
const analysisDates = {
  kind: "date-categories",
  dates: ["2024-01-01", "2024-01-03", "2024-01-09"],
} as const;
const analysisProps = {
  style: { ...comboProps.style, left: 0, top: 0, width: 640, height: 360 },
  legend: false,
  plotArea: { layout: { left: 90, top: 15, width: 450, height: 150 } },
  axes: {
    period: { kind: "date" },
    amount: { kind: "value", min: 0, max: 10, crossBetween: "between" },
  },
  dataTable: {
    showHorzBorder: true,
    showVertBorder: true,
    showOutline: true,
    showKeys: true,
    line: { color: "#8153A2" },
    style: { color: "#1C735A" },
  },
  groups: [
    {
      kind: "area",
      axes: analysisAxes,
      data: analysisDates,
      dropLines: { color: "#3E8B91" },
      series: [{ name: "Base", values: [2, 3, 4] }],
    },
    {
      kind: "column",
      axes: analysisAxes,
      data: analysisDates,
      stacking: "stacked",
      seriesLines: { color: "#7122A1" },
      series: [
        { name: "First", values: [1, 2, 3] },
        { name: "Second", values: [1, 1, 1] },
      ],
    },
    {
      kind: "line",
      axes: analysisAxes,
      data: analysisDates,
      dropLines: { color: "#21A070" },
      hiLowLines: { color: "#7812B4" },
      upDownBars: {
        gapWidth: 150,
        up: { fill: linearGradient(45, "#AA7121", "#FA6503"), border: "none" },
        down: { fill: "#184FBA", border: { color: "#721123" } },
      },
      series: [
        { name: "Start", values: [2, 4, null] },
        { name: "Peak", values: [8, 2, 1] },
        { name: "Finish", values: [5, 1, 3] },
      ],
    },
  ],
} as const;
export const analysisScenario: CapabilityScenario = {
  id: "mechanism-chart-data-table-and-analysis",
  capability: "chart",
  emitOptions: { embedFonts: "subset" },
  description:
    "Native table and group analysis for categorical and calendar series.",
  nativeCheckpoints: [
    "Edit a value and reopen the chart to inspect its data table and up/down bars.",
  ],
  visualCheckpoints: [
    "The first date rises, the next falls and the last has no start. The table preserves the empty value and all six series.",
  ],
  document: () =>
    deck({ width: 640, height: 360 }).append(
      slide({ id: "analysis" }).append(chart(analysisProps)),
    ),
  jsx: () =>
    createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "analysis" },
        createElement(Chart, analysisProps),
      ),
    ),
  assert({ validation }) {
    assert.deepEqual(validation.errors, []);
  },
  assertRelocatedRebuild(validation, pptx) {
    assert.deepEqual(validation.errors, []);
    const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
    assert.match(xml, /<c:dTable>/u);
    assert.match(xml, /<c:upBars><c:spPr><a:gradFill/u);
    assert.match(xml, /<c:serLines>/u);
  },
};

type ImportedChartSeries = {
  readonly errorBars?:
    | {
        readonly endCap?: boolean | undefined;
        readonly type?: string | undefined;
      }
    | undefined;
};

type ImportedChartGroup = {
  readonly kind: string;
  readonly series: readonly ImportedChartSeries[];
};

function firstChartProps(document: CommonNode): ChartProps {
  let found: ChartProps | undefined;
  const visit = (node: CommonNode): void => {
    if (found !== undefined) return;
    if (node.kind === "chart") {
      found = node.props as unknown as ChartProps;
      return;
    }
    for (const child of node.children) {
      if (child instanceof CommonNode) visit(child);
    }
  };
  visit(document);
  assert.ok(found, "expected an editable chart in the imported document");
  return found;
}

export type ChartMechanismKey =
  | "chart-data-table"
  | "chart-analysis-lines"
  | "chart-date-axis"
  | "chart-bubble"
  | "chart-column"
  | "chart-bar"
  | "chart-line"
  | "chart-area"
  | "chart-pie"
  | "chart-doughnut"
  | "chart-stock"
  | "chart-pie-of-pie"
  | "chart-bar-of-pie"
  | "chart-radar"
  | "chart-scatter"
  | "chart-placeholder"
  | "chart-data-labels"
  | "chart-trendline"
  | "chart-error-bars"
  | "chart-markers-and-points";

export const chartMechanismVerifications: Pick<
  ExhaustiveMechanismVerificationMap,
  ChartMechanismKey
> = {
  "chart-data-table": {
    scenario: analysisScenario,
    assertNative({ pptx, validation }) {
      const ch = validation.slides[0]?.objects[0]?.chart;
      assert.equal(ch?.series.length, 6);
      assert.deepEqual(ch?.series[3]?.values, [2, 4, null]);
      assert.deepEqual(ch?.embeddedWorkbook?.series[3]?.values, [2, 4, null]);
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      assert.match(
        xml,
        /<c:dTable><c:showHorzBorder val="1".*?<c:showVertBorder val="1".*?<c:showOutline val="1".*?<c:showKeys val="1".*?<c:spPr>.*?<c:txPr>/su,
      );
    },
    assertPaint({ initial, roundtrip }) {
      for (const result of [initial, roundtrip]) {
        const page = result.pages[0]!;
        assert.deepEqual(page.errors, []);
        const svg = page.svg ?? "";
        assert.match(svg, /fill="#1C735A"/iu);
        const table =
          svg.match(/<path d="([^"]+)" stroke="#8153A2"/iu)?.[1] ?? "";
        // Date centers are 115, 215 and 515. Interior borders bisect the unequal calendar intervals.
        const dividers = [...table.matchAll(/M([\d.]+) [\d.]+v/gu)].map((m) =>
          Number(m[1]),
        );
        for (const expected of [165, 365])
          assert.equal(
            dividers.filter((x) => Math.abs(x - expected) < 0.01).length,
            7,
          );
      }
    },
  },
  "chart-analysis-lines": {
    scenario: analysisScenario,
    assertNative({ pptx }) {
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      assert.match(
        xml,
        /<c:lineChart>.*?<c:dropLines>.*?<c:hiLowLines>.*?<c:upDownBars><c:gapWidth val="150".*?<c:upBars><c:spPr><a:gradFill.*?<c:downBars>.*?<c:marker/su,
      );
      assert.match(xml, /<c:barChart>.*?<c:serLines>.*?<c:axId/su);
    },
    assertPaint({ initial, roundtrip }) {
      for (const result of [initial, roundtrip]) {
        const svg = result.pages[0]?.svg ?? "";
        for (const [line, end] of [
          ["#21A070", 165],
          ["#7812B4", 135],
        ] as const) {
          const m = svg.match(
            new RegExp(
              `<path d="M([-.0-9]+) ([-.0-9]+)V([-.0-9]+)" fill="none" stroke="${line}"`,
              "iu",
            ),
          );
          assert.ok(m);
          assert.deepEqual(
            m.slice(1).map((s) => Math.round(Number(s))),
            [115, 45, end],
          );
        }
        const barRects = [
          ...svg.matchAll(
            /<rect x="([^"]+)" y="([^"]+)" width="([^"]+)" height="([^"]+)" fill="([^"]+)"/gu,
          ),
        ];
        for (const [fill, coords] of [
          [/^url\(#/u, [105, 90, 20, 45]],
          [/^#184FBA$/iu, [205, 105, 20, 45]],
        ] as const) {
          const bars = barRects.filter((r) => fill.test(r[5]!));
          assert.equal(bars.length, 1);
          assert.deepEqual(
            bars[0]!.slice(1, 5).map((s) => Math.round(Number(s))),
            coords,
          );
        }
        assert.match(svg, /stroke="#7122A1"/iu);
        assert.match(svg, /stroke="#3E8B91"/iu);
      }
    },
  },
  "chart-bubble": {
    scenario: bubbleScenario,
    assertNative({ pptx, validation }) {
      assert.deepEqual(validation.errors, []);
      const chart = validation.slides[0]?.objects[0]?.chart;
      assert.deepEqual(chart?.types, ["bubbleChart"]);
      assert.ok(chart);
      assert.deepEqual(
        chart.axes.map((axis) => axis.role),
        ["x", "y"],
      );
      assert.deepEqual(chart.series[0]?.size, [1, -4, null, 9, 16]);
      assert.deepEqual(
        chart.embeddedWorkbook?.series[0]?.size,
        chart.series[0]?.size,
      );
      assert.deepEqual(
        chart.series[0]?.errorBars?.map((bar) => bar.direction),
        ["x", "y"],
      );
      assert.equal(chart.series[0]?.trendlines?.[0]?.type, "linear");
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      for (const tag of [
        '<c:bubbleScale val="125"/>',
        '<c:sizeRepresents val="w"/>',
        '<c:showNegBubbles val="1"/>',
        '<c:varyColors val="1"/>',
        '<c:invertIfNegative val="0"/>',
        '<c:invertIfNegative val="1"/>',
        "<a:gradFill",
      ])
        assert.ok(xml.includes(tag), tag);
    },
    assertPaint({ initial, roundtrip }) {
      for (const paint of [initial, roundtrip]) {
        const svg = paint.pages[0]?.svg ?? "";
        assert.equal((svg.match(/<circle\b/gu) ?? []).length, 3);
        assert.match(svg, /<circle[^>]*fill="#FFFFFF"/iu);
        assert.match(svg, /<circle[^>]*fill="url\(#/u);
        assert.match(svg, /<circle[^>]*fill="#208954"/iu);
        for (const color of ["#643090", "#219094", "#348E22"])
          assert.ok(svg.includes(color), color);
      }
    },
  },
  "chart-date-axis": {
    scenario: calendarScenario,
    assertNative({ pptx, validation }) {
      assert.deepEqual(validation.errors, []);
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      for (const fragment of [
        "<c:dateAx>",
        '<c:majorTimeUnit val="months"',
        '<c:minorTimeUnit val="days"',
        'rot="1800000"',
        "<c:cat><c:numRef>",
        "Thousands sold",
      ])
        assert.ok(xml.includes(fragment), fragment);
    },
    assertPaint({ initial, roundtrip }) {
      for (const paint of [initial, roundtrip]) {
        const svg = paint.pages[0]?.svg ?? "";
        const xs = [...svg.matchAll(/<circle cx="([^"]+)"/gu)].map((m) =>
          Number(m[1]),
        );
        assert.deepEqual(paint.pages[0]?.errors, []);
        assert.equal(
          xs.length,
          3,
          paint === initial ? "authored date markers" : "imported date markers",
        );
        assert.ok(Math.abs((xs[1]! - xs[0]!) / (xs[2]! - xs[1]!) - 31) < 0.001);
        assert.match(svg, /rotate\(30 /u);
        assert.ok(svg.includes("<svg"));
      }
    },
  },
  "chart-placeholder": {
    scenario: chartPlaceholderRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const ch = validation.slides[0]?.objects[0];
      assert.equal(ch?.kind, "chart", `${stage} chart kind`);
      assert.deepEqual(ch?.placeholder, { type: "chart", idx: 12 });
      assert.equal(ch?.hasLocalTransform, true);
      assert.deepEqual(ch?.boxEmu, {
        x: 50 * 9525,
        y: 40 * 9525,
        width: 320 * 9525,
        height: 200 * 9525,
      });
      const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.match(slideXml, /<p:ph type="chart" idx="12"\/>/u);
      assert.match(slideXml, /<a:graphicFrameLocks noGrp="1"\/>/u);
    },
    assertPaint({ initial, roundtrip }) {
      assert.equal(initial.pages.length, 1);
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 1);
    },
  },
  "chart-column": {
    scenario: chartComboRoundtripScenario,
    assertNative({ stage, validation }) {
      assertComboNative(validation, stage);
    },
    assertPaint({ initial, roundtrip }) {
      for (const paint of [initial, roundtrip]) {
        const fills = [
          ...(paint.pages[0]?.svg ?? "").matchAll(
            /<rect [^>]*fill="(#[0-9a-f]+)" fill-opacity="1"/gi,
          ),
        ];
        assert.ok(fills.length >= 2);
        assert.equal(
          fills[0]?.[1],
          fills[1]?.[1],
          "multi-series chart retains the series color",
        );
      }
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 1);
    },
  },
  "chart-line": {
    scenario: chartComboRoundtripScenario,
    assertNative({ stage, validation }) {
      assertComboNative(validation, stage);
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 1);
    },
  },
  "chart-area": {
    scenario: chartComboRoundtripScenario,
    assertNative({ stage, validation }) {
      assertComboNative(validation, stage);
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 1);
    },
  },
  "chart-bar": {
    scenario: chartBarPieScatterRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const ch = validation.slides[0]?.objects[0]?.chart;
      assert.ok(ch);
      assert.deepEqual(ch.types, ["barChart"]);
      assert.equal(ch.groups[0]?.direction, "bar");
      assert.deepEqual(ch.series[0]?.categories, [
        "North",
        "North",
        "South",
        "East",
      ]);
      assert.deepEqual(ch.series[0]?.values, [-4, -15, null, 8]);
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      assert.match(xml, /<c:varyColors val="1"\/>/);
      assert.match(
        xml,
        /<c:invertIfNegative val="1"\/><c:dPt><c:idx val="1"\/><c:invertIfNegative val="0"\/>/,
      );
      assert.deepEqual(ch.embeddedWorkbook?.series[0]?.values, [
        -4,
        -15,
        null,
        8,
      ]);
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 3);
      for (const paint of [initial, roundtrip]) {
        const svg = paint.pages[0]?.svg ?? "";
        assert.match(svg, /<rect [^>]*fill="#FFFFFF" fill-opacity="1"/);
        assert.match(
          svg,
          /<rect [^>]*fill="#246EA9" fill-opacity="1"/,
          "the point explicitly disables inversion",
        );
        assert.match(
          svg,
          /<rect [^>]*fill="#23A176" fill-opacity="1"/,
          "the positive bar follows the null slot",
        );
      }
    },
  },
  "chart-pie": {
    scenario: chartBarPieScatterRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const ch = validation.slides[1]?.objects[0]?.chart;
      assert.ok(ch);
      assert.deepEqual(ch.types, ["pieChart"]);
      assert.equal(ch.groups[0]?.firstSliceAngle, 90);
      assert.deepEqual(ch.series[0]?.categories, [
        "Direct",
        "Partner",
        "Partner",
      ]);
      assert.deepEqual(ch.series[0]?.values, [40, 35, 25]);
      assert.deepEqual(
        ch.embeddedWorkbook?.series[0]?.values,
        ch.series[0]?.values,
      );
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart2.xml"]!);
      assert.match(xml, /<c:varyColors val="0"\/>/);
      assert.match(
        xml,
        /<\/c:tx><c:spPr><a:gradFill[^>]*>.*?val="AC2357".*?<a:lin /s,
      );
      assert.match(
        xml,
        /<c:dPt><c:idx val="0"\/><c:spPr><a:gradFill[^>]*>.*?<a:path /s,
      );
      assert.match(
        xml,
        /<c:dPt><c:idx val="1"\/><c:spPr><a:noFill\/><\/c:spPr>/,
      );
    },
    assertPaint({ initial, roundtrip }) {
      for (const paint of [initial, roundtrip]) {
        const svg = paint.pages[1]?.svg ?? "";
        assert.match(svg, /<path [^>]*fill="none" fill-opacity="1"/);
        for (const kind of ["linearGradient", "radialGradient"]) {
          const id = svg.match(new RegExp(`<${kind} id="([^"]+)"`))?.[1];
          assert.ok(id && svg.includes(`fill="url(#${id})"`), kind);
        }
      }
      assert.deepEqual(initial.pages[1]?.errors, []);
      assert.ok(initial.pages[1]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 3);
    },
  },
  "chart-stock": {
    scenario: stockScenario,
    assertNative({ pptx }) {
      assertStockFile(pptx);
    },
    assertPaint({ initial, roundtrip }) {
      for (const rendered of [initial, roundtrip])
        assertStockPaint(rendered.pages[0]!.svg!, rendered.pages[1]!.svg!);
    },
  },
  "chart-pie-of-pie": {
    scenario: ofPieScenario,
    assertNative({ validation, pptx }) {
      assertOfPieFile(validation, pptx);
    },
    assertPaint({ initial, roundtrip }) {
      for (const run of [initial, roundtrip])
        assertOfPiePaint(run.pages[0]!.svg!, "pieOfPie");
    },
  },
  "chart-bar-of-pie": {
    scenario: ofPieScenario,
    assertNative({ validation, pptx }) {
      assertOfPieFile(validation, pptx);
    },
    assertPaint({ initial, roundtrip }) {
      for (const run of [initial, roundtrip])
        assertOfPiePaint(run.pages[1]!.svg!, "barOfPie");
    },
  },
  "chart-radar": {
    scenario: radarScenario,
    assertNative({ pptx }) {
      assertRadarFile(pptx);
    },
    assertPaint({ initial, roundtrip }) {
      for (const rendered of [initial, roundtrip])
        assertRadarPaint(rendered.pages[0]!.svg!);
    },
  },
  "chart-scatter": {
    scenario: chartBarPieScatterRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const ch = validation.slides[2]?.objects[0]?.chart;
      assert.ok(ch);
      assert.deepEqual(ch.types, ["scatterChart"]);
      assert.deepEqual(ch.series[0]?.x, [1, null, 3, 4]);
      assert.deepEqual(ch.series[0]?.y, [10, 20, null, 40]);
      assert.deepEqual(ch.embeddedWorkbook?.series[0]?.y, ch.series[0]?.y);
    },
    assertPaint({ initial, roundtrip }) {
      for (const paint of [initial, roundtrip]) {
        const svg = paint.pages[2]?.svg ?? "";
        assert.match(
          svg,
          /<path [^>]*fill="url\(#/,
          "point zero has the automatic diamond marker",
        );
        assert.match(
          svg,
          /<path [^>]*fill="none" stroke="url\(#/,
          "point three retains its automatic cross marker after null slots",
        );
      }
      assert.deepEqual(initial.pages[2]?.errors, []);
      assert.ok(initial.pages[2]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 3);
    },
  },
  "chart-doughnut": {
    scenario: chartDoughnutRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const sharedChart = validation.slides[0]?.objects[0]?.chart;
      assert.ok(sharedChart);
      assert.deepEqual(sharedChart.types, ["doughnutChart"]);
      assert.equal(sharedChart.groups[0]?.holeSize, 55);
      assert.equal(sharedChart.extensions, undefined);
      assert.deepEqual(sharedChart.series[0]?.categories, [
        "Direct",
        "Partner",
        "Partner",
      ]);
      assert.deepEqual(sharedChart.series[1]?.categories, [
        "Direct",
        "Partner",
        "Partner",
      ]);

      const indChart = validation.slides[1]?.objects[0]?.chart;
      assert.ok(indChart);
      assert.deepEqual(indChart.types, ["doughnutChart"]);
      assert.deepEqual(indChart.extensions, ["c15"]);
      assert.deepEqual(indChart.series[0]?.categories, [
        "Direct",
        "Partner",
        "Partner",
      ]);
      assert.deepEqual(indChart.series[0]?.values, [30, 20, null]);
      assert.equal(indChart.series[0]?.showDataLabelsRange, true);
      assert.deepEqual(indChart.series[0]?.datalabelsRange?.categories, [
        "Direct",
        "Partner",
        "Partner",
      ]);
      assert.deepEqual(indChart.series[1]?.categories, ["Partner", "Direct"]);
      assert.deepEqual(indChart.series[1]?.values, [40, 10]);
      assert.equal(indChart.series[1]?.showDataLabelsRange, true);
      assert.deepEqual(indChart.series[1]?.datalabelsRange?.categories, [
        "Partner",
        "Direct",
      ]);
      assert.deepEqual(
        indChart.embeddedWorkbook?.series,
        indChart.series.map(
          ({ groupIndex, index, name, order, categories, values }) => ({
            groupIndex,
            index,
            name,
            order,
            categories,
            values,
          }),
        ),
      );
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.deepEqual(initial.pages[1]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.ok(initial.pages[1]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 2);
    },
  },
  "chart-data-labels": {
    scenario: chartPresentationRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const combo = validation.slides[0]?.objects[0]?.chart;
      assert.ok(combo, `${stage} missing combo chart`);
      const primaryLabels = combo.seriesDataLabels?.find(
        (entry) => entry.seriesIndex === 0,
      );
      assert.equal(
        primaryLabels?.dataLabels &&
          typeof primaryLabels.dataLabels === "object"
          ? primaryLabels.dataLabels.position
          : undefined,
        "outsideEnd",
      );
      assert.equal(
        primaryLabels?.pointDataLabels?.[1] &&
          typeof primaryLabels.pointDataLabels[1] === "object"
          ? primaryLabels.pointDataLabels[1].position
          : undefined,
        "insideEnd",
      );
      assert.equal(primaryLabels?.pointDataLabels?.[3], false);
      const mutedLabels = combo.seriesDataLabels?.find(
        (entry) => entry.seriesIndex === 1,
      );
      assert.equal(mutedLabels?.dataLabels, false);

      const pie = validation.slides[1]?.objects[1]?.chart;
      assert.ok(pie, `${stage} missing pie chart`);
      const pieLabels = pie.seriesDataLabels?.find(
        (entry) => entry.seriesIndex === 0,
      );
      assert.equal(
        pieLabels?.dataLabels && typeof pieLabels.dataLabels === "object"
          ? pieLabels.dataLabels.leaderLines
          : undefined,
        true,
      );
      assert.equal(
        pieLabels?.dataLabels && typeof pieLabels.dataLabels === "object"
          ? pieLabels.dataLabels.leaderLine?.color
          : undefined,
        "#1E293B",
      );

      const files = unzipSync(pptx);
      const chart1Xml = strFromU8(files["ppt/charts/chart1.xml"]!);
      assert.ok(chart1Xml.includes("<c:plotArea><c:layout/>"));
      const chart3Xml = strFromU8(files["ppt/charts/chart3.xml"]!);
      assert.ok(chart3Xml.includes("<c:separator> | </c:separator>"));
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.deepEqual(initial.pages[1]?.errors, []);
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[1]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.ok(initial.pages[1]?.svg?.includes("<svg"));
      assert.ok(roundtrip.pages[1]?.svg?.includes("#1E293B"));
    },
  },
  "chart-trendline": {
    scenario: chartPresentationRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      assert.match(xml, /<c:name>Outlook<\/c:name>/);
      assert.match(
        xml,
        /<c:trendlineLbl><c:tx>.*?<a:t>Estimate<\/a:t>.*?<\/c:tx><c:numFmt formatCode="0.00" sourceLinked="0"\/><c:txPr>.*?val="824726".*?<\/c:trendlineLbl>/s,
      );
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const combo = validation.slides[0]?.objects[0]?.chart;
      assert.ok(combo);
      assert.equal(combo.series[0]?.trendlines?.length, 2);
      assert.equal(combo.series[0]?.trendlines?.[0]?.type, "polynomial");
      assert.equal(combo.series[0]?.trendlines?.[0]?.order, 2);
      assert.equal(combo.series[0]?.trendlines?.[0]?.intercept, 5);
      assert.equal(combo.series[0]?.trendlines?.[0]?.forward, 1);
      assert.equal(combo.series[0]?.trendlines?.[0]?.backward, 0.5);
      assert.equal(combo.series[0]?.trendlines?.[0]?.displayEquation, true);
      assert.equal(combo.series[0]?.trendlines?.[0]?.displayRSquared, true);
      assert.equal(combo.series[0]?.trendlines?.[1]?.type, "linear");
      assert.equal(combo.series[1]?.trendlines, undefined);

      const scatter = validation.slides[1]?.objects[0]?.chart;
      assert.ok(scatter);
      assert.deepEqual(
        scatter.series[0]?.trendlines?.map((t) => t.type),
        ["exponential", "logarithmic", "power", "movingAverage"],
      );
      assert.equal(scatter.series[0]?.trendlines?.[3]?.period, 2);
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[1]?.errors, []);
      for (const paint of [initial, roundtrip]) {
        assert.ok(
          paint.pages[0]?.svg?.includes("#824726"),
          "custom trendline label paint",
        );
      }
      assert.ok(initial.pages[0]?.svg?.includes("#EF4444"));
      assert.ok(roundtrip.pages[0]?.svg?.includes("#EF4444"));
      for (const paint of [initial, roundtrip])
        assert.ok(
          paint.pages[1]?.svg?.includes("#11824B"),
          "formatted automatic equation survives font subsetting",
        );
      assert.ok(roundtrip.pages[1]?.svg?.includes("#EC4899"));
    },
  },
  "chart-error-bars": {
    scenario: chartPresentationRoundtripScenario,
    assertNative({ stage, validation, importedDocument }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const combo = validation.slides[0]?.objects[0]?.chart;
      assert.ok(combo);
      assert.equal(combo.series[0]?.errorBars?.[0]?.type, "fixed");
      assert.equal(combo.series[0]?.errorBars?.[0]?.value, 4);
      assert.equal(combo.series[0]?.errorBars?.[0]?.include, "plus");
      assert.equal(combo.series[0]?.errorBars?.[0]?.endCap, false);
      assert.equal(combo.series[1]?.errorBars, undefined);
      assert.equal(combo.series[2]?.errorBars?.[0]?.type, "percentage");

      if (stage === "roundtrip") {
        assert.ok(importedDocument);
        const groups = firstChartProps(importedDocument)
          .groups as unknown as readonly ImportedChartGroup[];
        const explicitNoCap = groups[0]?.series[0]?.errorBars;
        assert.equal(explicitNoCap?.endCap, false);
        const defaultCap = groups[1]?.series[0]?.errorBars;
        assert.equal(defaultCap?.type, "percentage");
        assert.equal(defaultCap?.endCap, undefined);
      }

      const scatter = validation.slides[1]?.objects[0]?.chart;
      assert.ok(scatter);
      assert.equal(scatter.series[0]?.errorBars?.length, 2);
      assert.equal(scatter.series[0]?.errorBars?.[0]?.direction, "x");
      assert.equal(scatter.series[0]?.errorBars?.[0]?.type, "custom");
      assert.equal(scatter.series[0]?.errorBars?.[1]?.direction, "y");
      assert.equal(scatter.series[0]?.errorBars?.[1]?.type, "standardError");
      assert.equal(
        scatter.series[1]?.errorBars?.[0]?.type,
        "standardDeviation",
      );
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[1]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("#111827"));
      assert.ok(roundtrip.pages[0]?.svg?.includes("#111827"));
      assert.ok(roundtrip.pages[1]?.svg?.includes("<svg"));
    },
  },
  "chart-markers-and-points": {
    scenario: chartPresentationRoundtripScenario,
    assertNative({ stage, validation, pptx }) {
      const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
      const title = xml.match(/<c:title>(.*?)<\/c:title>/su)?.[1] ?? "";
      assert.match(
        title,
        /<c:x val="0.039474"\/><c:y val="0.02439"\/><\/c:manualLayout>/u,
      );
      assert.match(
        title,
        /<c:overlay val="1"\/><c:spPr><a:noFill\/><a:ln[^>]*><a:solidFill><a:srgbClr val="135724"/u,
      );
      const legend = xml.match(/<c:legend>(.*?)<\/c:legend>/su)?.[1] ?? "";
      assert.match(
        legend,
        /<c:legendEntry><c:idx val="1"\/><c:delete val="1"\/><\/c:legendEntry>/u,
      );
      assert.match(
        legend,
        /<c:legendEntry><c:idx val="2"\/><c:txPr>.*?val="2E354A"/su,
      );
      assert.match(legend, /<c:w val="0.197368"\/><\/c:manualLayout>/u);
      assert.match(
        legend,
        /<c:overlay val="1"\/><c:spPr><a:gradFill.*?<a:path path="circle".*?<a:ln><a:noFill\/><\/a:ln>/su,
      );
      assert.match(xml, /<c:plotArea><c:layout\/>/u);
      assert.match(
        xml,
        /<a:lin ang="18900000".*?<a:prstDash val="dashDot"\/><\/a:ln><\/c:spPr><\/c:plotArea>/su,
      );
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const combo = validation.slides[0]?.objects[0]?.chart;
      assert.ok(combo);
      assert.equal(combo.series[2]?.marker?.symbol, "diamond");
      assert.equal(combo.series[2]?.marker?.size, 7);
      assert.equal(combo.series[2]?.smooth, true);

      const pie = validation.slides[1]?.objects[1]?.chart;
      assert.ok(pie);
      assert.equal(pie.series[0]?.pointExplosions?.[0], 18);
    },
    assertPaint({ initial, roundtrip }) {
      for (const result of [initial, roundtrip]) {
        const svg = result.pages[0]?.svg ?? "";
        for (const [tag, color] of [
          ["linearGradient", "#CDBA98"],
          ["radialGradient", "#D3CAB4"],
        ]) {
          const id = svg.match(
            new RegExp(
              `<${tag} id="([^"]+)"[^>]*><stop[^>]*stop-color="${color}"`,
              "u",
            ),
          )?.[1];
          assert.ok(id);
          assert.ok(svg.includes(`fill="url(#${id})"`));
        }
        assert.ok(svg.includes('stroke="#135724"'));
        assert.ok(svg.includes("#2E354A"));
      }
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.deepEqual(roundtrip.pages[1]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("#F59E0B"));
      assert.ok(roundtrip.pages[0]?.svg?.includes("#F59E0B"));
      assert.ok(roundtrip.pages[0]?.svg?.includes("#DC2626"));
    },
  },
};
