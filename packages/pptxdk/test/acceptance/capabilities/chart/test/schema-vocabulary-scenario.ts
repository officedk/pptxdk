import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import type { CommonNode } from "@officedk/pptxdk";
import {
  after,
  appear,
  breathe,
  collapse,
  createMotionScopeHandle,
  disappear,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
  spin,
  spinIn,
  spinOut,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { type ColorMap } from "@officedk/pptxdk";
import { type ChartProps } from "@officedk/pptxdk/react";
import {
  type BoxAuthorProps,
  type ShapeAuthorProps,
} from "@officedk/pptxdk/vanilla";
import {
  box,
  chart,
  deck,
  motionScope,
  shape,
  slide,
  text,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Box,
  Chart,
  Deck,
  MotionScope,
  Shape,
  Slide,
  Text,
} from "../../../adapters.ts";

const jostRegular = readFileSync(
  new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
);
const jostItalic = readFileSync(
  new URL("../../../../assets/fonts/Jost-400-Italic.ttf", import.meta.url),
);
const jostBold = readFileSync(
  new URL("../../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
);
const coverageFont = font("Jost*", [
  { weight: 400, style: "normal", data: jostRegular },
  { weight: 400, style: "italic", data: jostItalic },
  { weight: 700, style: "normal", data: jostBold },
]);

const categories = ["A", "B", "C"] as const;
const data = { kind: "shared-categories" as const, categories };
const series = [{ name: "S", values: [1, 2, 3] }] as const;
const axisGroup = (axis: string, valueAxis = "value") => ({
  kind: "column" as const,
  axes: { category: axis, value: valueAxis },
  data,
  series,
});

type BoxStyle = NonNullable<BoxAuthorProps["style"]>;
type StartAt = NonNullable<ChartProps["startAt"]>;
type EntranceDeclaration = Exclude<
  NonNullable<ChartProps["enter"]>,
  readonly unknown[]
>;
type ExitDeclaration = Exclude<
  NonNullable<ChartProps["exit"]>,
  readonly unknown[]
>;
type EmphasisDeclaration = Exclude<
  NonNullable<ChartProps["emphasis"]>,
  readonly unknown[]
>;

function frame(index: number): NonNullable<ChartProps["style"]> {
  return {
    position: "absolute",
    left: 8 + (index % 4) * 156,
    top: 8 + Math.floor(index / 4) * 86,
    width: 148,
    height: 78,
    fontFamily: coverageFont,
    fontSize: 9,
  };
}

function vocabularyChart(
  id: string,
  props: Partial<ChartProps>,
  index = 0,
): ChartProps {
  return {
    id,
    legend: false,
    style: frame(index),
    ...props,
  } as ChartProps;
}

const axisStyleCharts: readonly ChartProps[] = [
  vocabularyChart("axis-style-a", {
    axes: {
      cat: {
        kind: "category",
        style: {
          align: "left",
          verticalAlign: "top",
          fontWeight: "bold",
          eastAsianFontFamily: "major",
          textDecoration: "underline",
          textTransform: "uppercase",
          textShadow: "none",
          textStroke: "none",
          color: {
            type: "linear-gradient",
            angle: 45,
            stops: [
              { position: 0, color: "#DC2626" },
              { position: 1, color: "#2563EB" },
            ],
          },
        },
      },
      value: { kind: "value" },
    },
    groups: [axisGroup("cat")],
  }),
  vocabularyChart("axis-style-b", {
    axes: {
      cat: { kind: "category" },
      value: {
        kind: "value",
        style: {
          align: "center",
          verticalAlign: "middle",
          fontWeight: "normal",
          eastAsianFontFamily: "minor",
          textDecoration: "line-through",
          textTransform: "none",
          textStroke: { style: "dashed", color: "#0F766E", width: 1 },
          color: {
            type: "radial-gradient",
            stops: [
              { position: 0, color: "#F59E0B" },
              { position: 1, color: "#7C3AED" },
            ],
          },
        },
      },
    },
    groups: [axisGroup("cat")],
  }),
  vocabularyChart("axis-style-c", {
    axes: {
      cat: { kind: "category" },
      value: {
        kind: "value",
        style: {
          align: "right",
          verticalAlign: "bottom",
          textDecoration: "none",
          textStroke: { style: "dotted", color: "#1E293B", width: 1 },
          fontFamily: coverageFont,
        },
      },
    },
    groups: [axisGroup("cat")],
  }),
  vocabularyChart("axis-style-d", {
    axes: {
      cat: {
        kind: "category",
        style: {
          align: "justify",
          textStroke: { style: "solid", color: "#334155", width: 1 },
          fontFamily: coverageFont,
        },
      },
      value: { kind: "value" },
    },
    groups: [axisGroup("cat")],
  }),
];

const gridlineColors = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "bg1",
  "bg2",
  "dk1",
  "dk2",
  "folHlink",
  "hlink",
  "lt1",
  "lt2",
  "tx1",
  "tx2",
] as const;
const gridlineDashes = [
  "solid",
  "dash",
  "dot",
  "dashDot",
  "longDash",
  "longDashDot",
  "longDashDotDot",
] as const;
const gridlineCharts = gridlineColors.map((color, index) =>
  vocabularyChart(
    `gridline-${color}`,
    {
      axes: {
        cat: { kind: "category" },
        value: {
          kind: "value",
          gridlines: {
            color,
            dash: gridlineDashes[index % gridlineDashes.length],
          },
        },
      },
      groups: [axisGroup("cat")],
    },
    index,
  ),
);

const displayUnits = [
  "hundreds",
  "thousands",
  "tenThousands",
  "hundredThousands",
  "millions",
  "tenMillions",
  "hundredMillions",
  "billions",
  "trillions",
] as const;
const displayUnitCharts = displayUnits.map((unit, index) =>
  vocabularyChart(
    `display-unit-${unit}`,
    {
      axes: {
        cat: { kind: "category" },
        value: { kind: "value", displayUnits: unit },
      },
      groups: [axisGroup("cat")],
    },
    index,
  ),
);

const dateAxisCharts: readonly ChartProps[] = [
  vocabularyChart("date-months", {
    axes: {
      cat: { kind: "date", baseUnit: "months" },
      value: { kind: "value" },
    },
    groups: [
      {
        kind: "column",
        axes: { category: "cat", value: "value" },
        data: {
          kind: "date-categories",
          dates: ["2024-01-01", "2024-02-01", "2024-03-01"],
        },
        series,
      },
    ],
  }),
  vocabularyChart(
    "date-years",
    {
      axes: {
        cat: { kind: "date", baseUnit: "years" },
        value: { kind: "value" },
      },
      groups: [
        {
          kind: "column",
          axes: { category: "cat", value: "value" },
          data: {
            kind: "date-categories",
            dates: ["2022-01-01", "2023-01-01", "2024-01-01"],
          },
          series,
        },
      ],
    },
    1,
  ),
  vocabularyChart(
    "axis-crossings",
    {
      axes: {
        cat: { kind: "category" },
        value: {
          kind: "value",
          crosses: "max",
          majorTickMark: "none",
          tickLabelPosition: "nextTo",
        },
      },
      groups: [axisGroup("cat")],
    },
    2,
  ),
];

const colorMap = (bg1: ColorMap["bg1"]): ColorMap =>
  ({
    bg1,
    tx1: "dk1",
    bg2: "lt2",
    tx2: "dk2",
    accent1: "accent1",
    accent2: "accent2",
    accent3: "accent3",
    accent4: "accent4",
    accent5: "accent5",
    accent6: "accent6",
    hlink: "hlink",
    folHlink: "folHlink",
  }) as const;
const colorMapValues = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "dk1",
  "dk2",
  "folHlink",
  "hlink",
  "lt1",
  "lt2",
] as const;
const colorMapCharts = colorMapValues.map((bg1, index) =>
  vocabularyChart(
    `color-map-${bg1}`,
    {
      colorMapOverride: colorMap(bg1),
      axes: { cat: { kind: "category" }, value: { kind: "value" } },
      groups: [axisGroup("cat")],
    },
    index,
  ),
);

const themeChart = vocabularyChart("theme-format-scheme", {
  axes: { cat: { kind: "category" }, value: { kind: "value" } },
  groups: [axisGroup("cat")],
  themeOverride: {
    formatScheme: {
      fillStyles: [
        { kind: "none" },
        { kind: "solid", color: { color: "phClr" } },
        {
          kind: "gradient",
          stops: [
            { position: 0, color: { color: "phClr" } },
            { position: 1, color: { color: "#FFFFFF" } },
          ],
          path: { shape: "circle" },
        },
        {
          kind: "gradient",
          stops: [
            { position: 0, color: { color: "#123456" } },
            { position: 1, color: { color: "#FFFFFF" } },
          ],
          path: { shape: "rect" },
        },
        {
          kind: "gradient",
          stops: [
            { position: 0, color: { color: "#123456" } },
            { position: 1, color: { color: "#FFFFFF" } },
          ],
          path: { shape: "shape" },
        },
      ],
      lineStyles: [
        { align: "ctr", cap: "flat", compound: "sng" },
        { align: "in", cap: "rnd", compound: "dbl" },
        { cap: "sq", compound: "thickThin" },
        { compound: "thinThick" },
        { compound: "tri" },
      ],
    },
  },
});

const chartTimingScope = createMotionScopeHandle();

const chartOptionCharts: readonly ChartProps[] = [
  vocabularyChart("group-labels-off", {
    groups: [{ kind: "column", data, series, dataLabels: false }],
  }),
  vocabularyChart(
    "radar-outline",
    {
      groups: [{ kind: "radar", data, series, filled: false }],
    },
    1,
  ),
  vocabularyChart(
    "bubble-area",
    {
      groups: [
        {
          kind: "bubble",
          data: { kind: "xy" },
          sizeRepresents: "area",
          series: [{ name: "B", x: [1, 2], y: [2, 3], size: [3, 4] }],
        },
      ],
    },
    2,
  ),
  vocabularyChart(
    "custom-error-bars",
    {
      groups: [
        {
          kind: "column",
          data,
          series: [
            {
              name: "Custom",
              values: [1, 2, 3],
              errorBars: {
                type: "custom",
                plus: [1, 2, 3],
                minus: [1, 1, 1],
              },
            },
          ],
        },
      ],
    },
    3,
  ),
  vocabularyChart(
    "title-choices",
    {
      title: { text: "Bare title", fill: "none", border: "none" },
      link: { action: "home" },
      groups: [axisGroup("cat")],
      axes: { cat: { kind: "category" }, value: { kind: "value" } },
    },
    4,
  ),
  vocabularyChart(
    "trendline-defaults",
    {
      groups: [
        {
          kind: "column",
          axes: { category: "cat", value: "value" },
          data,
          series: [
            {
              name: "Default flags",
              values: [1, 2, 3],
              trendlines: [{ type: "linear" }],
              errorBars: { type: "fixed", value: 1 },
            },
          ],
        },
      ],
      axes: { cat: { kind: "category" }, value: { kind: "value" } },
    },
    5,
  ),
  ...(
    [
      ["start", chartTimingScope.start],
      ["end", chartTimingScope.end],
      ["named", chartTimingScope.cue("cue")],
      ["offset", after(chartTimingScope.start, 100)],
    ] as readonly (readonly [string, StartAt])[]
  ).map(([label, startAt], index) =>
    vocabularyChart(
      `start-at-${label}`,
      {
        enter: fade(),
        startAt,
        groups: [axisGroup("cat")],
        axes: { cat: { kind: "category" }, value: { kind: "value" } },
      },
      5 + index,
    ),
  ),
];

const seriesLabelCharts: readonly ChartProps[] = [
  vocabularyChart("series-labels-column", {
    groups: [
      {
        kind: "column",
        data,
        series: [
          {
            name: "Base",
            values: [1, 2, 3],
            dataLabels: {
              value: true,
              position: "insideBase",
              style: {
                align: "left",
                verticalAlign: "top",
                fontWeight: "normal",
                eastAsianFontFamily: "major",
                textDecoration: "none",
                textTransform: "none",
                textStroke: { style: "solid", color: "#1E293B", width: 1 },
              },
            },
          },
          {
            name: "End",
            values: [2, 3, 4],
            dataLabels: {
              value: true,
              position: "insideEnd",
              style: {
                align: "center",
                verticalAlign: "middle",
                eastAsianFontFamily: "minor",
                textDecoration: "line-through",
                textTransform: "uppercase",
              },
            },
          },
          {
            name: "Outside",
            values: [3, 4, 5],
            dataLabels: {
              value: true,
              position: "outsideEnd",
              style: {
                align: "right",
                verticalAlign: "bottom",
                eastAsianFontFamily: coverageFont,
              },
            },
          },
          ...gridlineColors.slice(1).map((color) => ({
            name: color,
            values: [1, 2, 3],
            dataLabels: {
              value: true,
              style: {
                textShadow: { color, blur: 2, distance: 1, angle: 45 },
              },
            },
          })),
        ],
      },
    ],
    title: {
      text: "Gradient Title",
      fill: {
        type: "linear-gradient",
        angle: 90,
        stops: [
          { position: 0, color: "#EFF6FF" },
          { position: 1, color: "#DBEAFE" },
        ],
      },
    },
    plotArea: {
      fill: {
        type: "radial-gradient",
        stops: [
          { position: 0, color: "#FFFFFF" },
          { position: 1, color: "#F1F5F9" },
        ],
      },
    },
    dataTable: {
      style: {
        color: {
          type: "linear-gradient",
          angle: 45,
          stops: [
            { position: 0, color: "#1E293B" },
            { position: 1, color: "#2563EB" },
          ],
        },
      },
    },
    legend: {
      position: "bottom",
      entries: {
        0: {
          style: {
            color: {
              type: "linear-gradient",
              angle: 45,
              stops: [
                { position: 0, color: "#0F172A" },
                { position: 1, color: "#0284C7" },
              ],
            },
          },
        },
      },
    },
  }),
  vocabularyChart(
    "series-labels-line",
    {
      dataTable: {
        style: {
          color: {
            type: "radial-gradient",
            stops: [
              { position: 0, color: "#0F766E" },
              { position: 1, color: "#1D4ED8" },
            ],
          },
        },
      },
      groups: [
        {
          kind: "line",
          data,
          series: [
            {
              name: "Bottom",
              values: [1, 2, 3],
              dataLabels: {
                value: true,
                position: "bottom",
                style: { align: "justify" },
              },
            },
            {
              name: "Left",
              values: [2, 3, 4],
              dataLabels: { value: true, position: "left" },
            },
            {
              name: "Right",
              values: [3, 4, 5],
              dataLabels: { value: true, position: "right" },
            },
            {
              name: "Top",
              values: [4, 5, 6],
              dataLabels: { value: true, position: "top" },
            },
          ],
        },
      ],
    },
    1,
  ),
  vocabularyChart(
    "series-labels-pie",
    {
      groups: [
        {
          kind: "pie",
          data,
          series: [
            {
              name: "Best fit",
              values: [1, 2, 3],
              dataLabels: {
                value: true,
                position: "bestFit",
                leaderLines: { color: "accent1", dash: "dashDot" },
              },
            },
          ],
        },
      ],
    },
    2,
  ),
];

const splitCharts = (
  [
    { kind: "auto" },
    { kind: "position", count: 1 },
    { kind: "value", threshold: 2 },
    { kind: "percent", threshold: 50 },
    { kind: "custom", indices: [0] },
  ] as const
).map((split, index) =>
  vocabularyChart(
    `of-pie-split-${split.kind}`,
    {
      groups: [
        {
          kind: "pieOfPie",
          data,
          series,
          split,
          summarySlice: {
            label: "Other",
            fill: "#123456",
            border: "none",
          },
        },
      ],
    },
    index,
  ),
);

const markerSymbols = [
  "none",
  "auto",
  "circle",
  "square",
  "diamond",
  "triangle",
  "plus",
  "x",
  "star",
  "dot",
  "dash",
] as const;
const stockMarkerCharts = markerSymbols.map((symbol, index) =>
  vocabularyChart(
    `stock-high-marker-${symbol}`,
    {
      groups: [
        {
          kind: "stock",
          data,
          high: { name: "High", values: [3, 2, 4], marker: { symbol } },
          low: { name: "Low", values: [1, 1, 2] },
          close: { name: "Close", values: [2, 2, 3] },
        },
      ],
    },
    index,
  ),
);

const motionCharts: readonly ChartProps[] = [
  ...(
    [
      ["appear", appear()],
      ["fade", fade()],
      ["wipe-left", wipe({ from: "left" })],
      ["wipe-right", wipe({ from: "right" })],
      ["wipe-top", wipe({ from: "top" })],
      ["wipe-bottom", wipe({ from: "bottom" })],
      ["zoom", zoom()],
      ["fly", fly({ from: "left" })],
      ["float-up", floatUp()],
      ["float-down", floatDown()],
      ["spin-in", spinIn()],
      ["stretch", stretch()],
    ] as readonly (readonly [string, EntranceDeclaration])[]
  ).map(([label, effect], index) =>
    vocabularyChart(
      `enter-${label}`,
      {
        enter: effect,
        groups: [axisGroup("cat")],
        axes: { cat: { kind: "category" }, value: { kind: "value" } },
      },
      index,
    ),
  ),
  ...(
    [
      ["series", "series"],
      ["category", "category"],
      ["series-elements", "seriesElements"],
      ["category-elements", "categoryElements"],
    ] as const
  ).map(([label, by], index) =>
    vocabularyChart(
      `enter-by-${label}`,
      {
        enter: fade({ by }),
        groups: [axisGroup("cat")],
        axes: { cat: { kind: "category" }, value: { kind: "value" } },
      },
      12 + index,
    ),
  ),
  ...(
    [
      ["fade-out", fadeOut()],
      ["wipe-out", wipeOut({ from: "top" })],
      ["fly-out", flyOut({ from: "right" })],
      ["zoom-out", zoomOut()],
      ["float-out", floatOut()],
      ["spin-out", spinOut()],
      ["collapse", collapse()],
      ["disappear", disappear()],
    ] as readonly (readonly [string, ExitDeclaration])[]
  ).map(([label, effect], index) =>
    vocabularyChart(
      `exit-${label}`,
      {
        exit: effect,
        groups: [axisGroup("cat")],
        axes: { cat: { kind: "category" }, value: { kind: "value" } },
      },
      16 + index,
    ),
  ),
  vocabularyChart(
    "enter-stepped",
    {
      enter: { type: "stepped-effect", step: 1, effect: fade() },
      groups: [axisGroup("cat")],
      axes: { cat: { kind: "category" }, value: { kind: "value" } },
    },
    24,
  ),
  vocabularyChart(
    "exit-stepped",
    {
      exit: { type: "stepped-effect", step: 1, effect: fadeOut() },
      groups: [axisGroup("cat")],
      axes: { cat: { kind: "category" }, value: { kind: "value" } },
    },
    25,
  ),
];

const boxStyles: readonly BoxStyle[] = [
  { display: "block" },
  { display: "flex" },
  { display: "grid" },
  { display: "none" },
  { display: "flex", flexDirection: "row" },
  { display: "flex", flexDirection: "row-reverse" },
  { display: "flex", flexDirection: "column" },
  { display: "flex", flexDirection: "column-reverse" },
  { display: "flex", flexWrap: "wrap" },
  { display: "flex", flexWrap: "nowrap" },
  { display: "flex", justifyContent: "start" },
  { display: "flex", justifyContent: "end" },
  { display: "flex", justifyContent: "center" },
  { display: "flex", justifyContent: "flex-start" },
  { display: "flex", justifyContent: "flex-end" },
  { display: "flex", justifyContent: "space-between" },
  { display: "flex", justifyContent: "space-around" },
  { display: "flex", justifyContent: "space-evenly" },
  { display: "flex", alignItems: "start" },
  { display: "flex", alignItems: "end" },
  { display: "flex", alignItems: "center" },
  { display: "flex", alignItems: "flex-start" },
  { display: "flex", alignItems: "flex-end" },
  { display: "flex", alignItems: "baseline" },
  { display: "flex", alignItems: "stretch" },
  { display: "flex", alignContent: "start" },
  { display: "flex", alignContent: "end" },
  { display: "flex", alignContent: "center" },
  { display: "flex", alignContent: "flex-start" },
  { display: "flex", alignContent: "flex-end" },
  { display: "flex", alignContent: "space-between" },
  { display: "flex", alignContent: "space-around" },
  { display: "flex", alignContent: "space-evenly" },
  { display: "flex", alignContent: "stretch" },
  { display: "grid", justifyItems: "start" },
  { display: "grid", justifyItems: "end" },
  { display: "grid", justifyItems: "center" },
  { display: "grid", justifyItems: "flex-start" },
  { display: "grid", justifyItems: "flex-end" },
  { display: "grid", justifyItems: "stretch" },
  { position: "relative" },
  { position: "static" },
  { position: "relative", inset: "auto" },
  { width: "auto" },
];

function boxPageStyle(index: number): BoxStyle {
  const variant = boxStyles[index]!;
  return {
    width: 68,
    height: 52,
    border: { color: "#94A3B8", width: 1 },
    ...(variant.position === "static"
      ? {}
      : {
          position: "absolute" as const,
          left: 6 + (index % 8) * 78,
          top: 6 + Math.floor(index / 8) * 62,
          ...(variant.width === "auto" ? { right: 20 } : {}),
        }),
    ...variant,
  };
}

function pageCharts(pages: readonly (readonly ChartProps[])[]) {
  return pages.map((charts, index) =>
    createElement(
      Slide,
      { id: `vocabulary-${index + 1}` },
      ...(charts === chartOptionCharts
        ? [
            createElement(MotionScope, {
              scope: chartTimingScope,
              publishEnd: chartTimingScope.cue("cue"),
            }),
          ]
        : []),
      ...charts.map((props) => createElement(Chart, props)),
    ),
  );
}

function pageChartsDocument(pages: readonly (readonly ChartProps[])[]) {
  return pages.map((charts, index) =>
    slide({ id: `vocabulary-${index + 1}` }).append(
      ...(charts === chartOptionCharts
        ? [
            motionScope(chartTimingScope, {
              publishEnd: chartTimingScope.cue("cue"),
            }),
          ]
        : []),
      ...charts.map((props) => chart(props)),
    ),
  );
}

const chartPages: readonly (readonly ChartProps[])[] = [
  axisStyleCharts,
  gridlineCharts,
  displayUnitCharts,
  dateAxisCharts,
  colorMapCharts,
  [themeChart],
  chartOptionCharts,
  seriesLabelCharts,
  splitCharts,
  stockMarkerCharts,
  motionCharts.slice(0, 13),
  motionCharts.slice(13),
];

const boxPages = Array.from(
  { length: Math.ceil(boxStyles.length / 16) },
  (_, page) => boxStyles.slice(page * 16, page * 16 + 16),
);

const emphasisShapes: readonly {
  readonly id: string;
  readonly style: NonNullable<ShapeAuthorProps["style"]>;
  readonly emphasis: EmphasisDeclaration;
}[] = [
  {
    id: "emphasis-spin",
    style: {
      position: "absolute",
      left: 10,
      top: 10,
      width: 80,
      height: 60,
      background: "#123456",
      fontFamily: coverageFont,
    },
    emphasis: spin(),
  },
  {
    id: "emphasis-fill",
    style: {
      position: "absolute",
      left: 100,
      top: 10,
      width: 80,
      height: 60,
      background: "#334155",
      fontFamily: coverageFont,
    },
    emphasis: fillColor({ from: "#112233", to: "#445566" }),
  },
  {
    id: "emphasis-breathe",
    style: {
      position: "absolute",
      left: 190,
      top: 10,
      width: 80,
      height: 60,
      background: "#475569",
      fontFamily: coverageFont,
    },
    emphasis: breathe({ period: 200, from: "#112233", to: "#445566" }),
  },
  {
    id: "emphasis-stepped",
    style: {
      position: "absolute",
      left: 280,
      top: 10,
      width: 80,
      height: 60,
      background: "#64748B",
      fontFamily: coverageFont,
    },
    emphasis: { type: "stepped-effect", step: 1, effect: spin() },
  },
  {
    id: "emphasis-repeated",
    style: {
      position: "absolute",
      left: 370,
      top: 10,
      width: 80,
      height: 60,
      background: "#94A3B8",
      fontFamily: coverageFont,
    },
    emphasis: {
      type: "repeated-effect",
      count: "forever",
      effect: breathe({ period: 200, from: "#112233", to: "#445566" }),
    },
  },
];

const textMotionBy: readonly ("paragraph" | "word" | "letter")[] = [
  "paragraph",
  "word",
  "letter",
];

function countChartProps(
  node: CommonNode,
  predicate: (props: Readonly<Record<string, unknown>>) => boolean,
): number {
  let count = predicate(node.props) ? 1 : 0;
  for (const child of node.children) {
    if (typeof child === "object" && child !== null && "props" in child) {
      count += countChartProps(child as CommonNode, predicate);
    }
  }
  return count;
}

export const chartSchemaVocabularyScenario: CapabilityScenario = {
  id: "chart-schema-vocabulary",
  capability: "chart",
  description:
    "Dual-author coverage pages for every chart group option and shared author vocabulary value that influences written chart output: axis styles and crossings, gridline colors and dashes, display units, date bases, color maps, theme format schemes, data labels, error bars, of-pie splits, stock markers, motion declarations, and layout styles.",
  visualCheckpoints: [
    "Vocabulary pages render small charts with styled axes, colored and dashed gridlines, display units, date axes, chart color maps, theme overrides, data-label placements, split pies, stock markers, motion declarations, and layout containers without preview errors.",
  ],
  nativeCheckpoints: [
    "Open the vocabulary deck in PowerPoint/WPS and edit any chart or layout container to confirm each authored option remains editable and native.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      ...pageCharts(chartPages),
      ...boxPages.map((styles, page) =>
        createElement(
          Slide,
          { id: `vocabulary-boxes-${page + 1}` },
          ...styles.map((style, index) =>
            createElement(Box, {
              id: `box-${page}-${index}`,
              style: boxPageStyle(page * 16 + index),
            }),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "vocabulary-motion-shapes" },
        ...emphasisShapes.map(({ id, style, emphasis }) =>
          createElement(Shape, { id, style, emphasis }, "fill"),
        ),
        ...textMotionBy.map((by, index) =>
          createElement(
            Text,
            {
              id: `motion-text-${by}`,
              style: {
                position: "absolute",
                left: 10 + index * 110,
                top: 110,
                width: 96,
                height: 60,
                fontFamily: coverageFont,
              },
              enter: fade({ by }),
            },
            by,
          ),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      ...pageChartsDocument(chartPages),
      ...boxPages.map((styles, page) =>
        slide({ id: `vocabulary-boxes-${page + 1}` }).append(
          ...styles.map((style, index) =>
            box({
              id: `box-${page}-${index}`,
              style: boxPageStyle(page * 16 + index),
            }),
          ),
        ),
      ),
      slide({ id: "vocabulary-motion-shapes" }).append(
        ...emphasisShapes.map(({ id, style, emphasis }) =>
          shape("fill", { id, style, emphasis }),
        ),
        ...textMotionBy.map((by, index) =>
          text(by, {
            id: `motion-text-${by}`,
            style: {
              position: "absolute",
              left: 10 + index * 110,
              top: 110,
              width: 96,
              height: 60,
              fontFamily: coverageFont,
            },
            enter: fade({ by }),
          }),
        ),
      ),
    );
  },
  assert({ pptx, validation, preview }) {
    assert.deepEqual(validation.errors, []);
    assert.equal(preview.pages.length, chartPages.length + boxPages.length + 1);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
      assert.ok(page.svg?.includes("<svg"));
    }
    const archive = unzipSync(pptx);
    const firstChart = strFromU8(archive["ppt/charts/chart1.xml"]!);
    assert.ok(firstChart.includes("<c:valAx>"));
    const chartParts = Object.keys(archive).filter((part) =>
      /^ppt\/charts\/chart\d+\.xml$/u.test(part),
    );
    const chartXml = chartParts.map((part) => strFromU8(archive[part]!));
    assert.ok(chartXml.some((xml) => xml.includes('<c:dispRSqr val="0"/>')));
    assert.ok(chartXml.some((xml) => xml.includes('<c:dispEq val="0"/>')));
    assert.ok(chartXml.some((xml) => xml.includes('<c:noEndCap val="0"/>')));
  },
  async assertNative({ openEditableDocument }) {
    assert.ok(openEditableDocument !== undefined);
    const editable = await openEditableDocument();
    assert.deepEqual(editable.report.diagnostics, []);
    assert.equal(
      countChartProps(
        editable.document,
        (props) => props.colorMapOverride !== undefined,
      ),
      colorMapCharts.length,
    );
    assert.equal(
      countChartProps(editable.document, (props) => {
        const override = props.themeOverride as
          | { readonly formatScheme?: unknown }
          | undefined;
        return override?.formatScheme !== undefined;
      }),
      1,
    );
  },
};
