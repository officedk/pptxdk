import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  codegen,
  CommonNode,
  defaultColorMap,
  emit,
  importPptx,
  preview,
  resolve,
} from "@officedk/pptxdk";
import { previewPng } from "@officedk/pptxdk/node";
import {
  Chart,
  Deck,
  Group,
  Shape,
  Slide,
  SlideMaster,
  SlideLayout,
  type ChartProps,
} from "@officedk/pptxdk/react";
import {
  chart,
  deck,
  defineSlideLayout,
  slideMaster,
  slideLayout,
  fade,
  linearGradient,
  font,
  group,
  shape,
  slide,
} from "@officedk/pptxdk/vanilla";
import { decodePng } from "@pptxdk/preview/png";
import { validatePptx, type ValidationResult } from "@pptxdk/validation";
import { it } from "vitest";

import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const seriesValues = [3, 7];
const categories = ["North", "South"];
const labelText = "Verified\nRevenue";
const marker = {
  name: "Marker",
  style: {
    position: "absolute",
    left: 20,
    top: 30,
    width: 10,
    height: 10,
    background: "accent1",
  },
} as const;
const chartProps = {
  name: "Quarterly results",
  style: {
    position: "absolute",
    left: 45,
    top: 30,
    width: 320,
    height: 200,
    fontFamily: "major",
  },
  plotArea: { layout: { left: 20, top: 20, width: 280, height: 160 } },
  colorMapOverride: { ...defaultColorMap, accent1: "accent2" },
  themeOverride: {
    colors: { accent2: "#327051", accent3: "#B11D60" },
    fonts: {
      major: font("Jost*", [
        {
          weight: 400,
          data: new Uint8Array(
            readFileSync(
              new URL(
                "../../../../assets/fonts/Jost-400-Book.ttf",
                import.meta.url,
              ),
            ),
          ),
        },
      ]),
    },
  },
  axes: {
    category: { kind: "category", visible: false },
    value: { kind: "value", visible: false },
  },
  groups: [
    {
      kind: "column",
      axes: { category: "category", value: "value" },
      data: { kind: "shared-categories", categories },
      series: [
        {
          name: "Revenue",
          values: seriesValues,
          points: {
            1: {
              dataLabels: {
                text: labelText,
                position: "center",
                style: { color: "accent3", fontFamily: "major" },
              },
            },
          },
        },
      ],
    },
  ],
} as const satisfies ChartProps;

const layout = defineSlideLayout({
  id: "data",
  name: "Data",
  placeholders: { plot: { type: "chart", idx: 12, style: chartProps.style } },
});
const frames = {
  title: { text: "Measurements", overlay: true },
  legend: { position: "bottom", overlay: true },
  plotArea: { fill: linearGradient(30, "#E1F4FA", "#F3E2EF") },
} as const;
const bubbles = {
  ...frames,
  name: "Measurements",
  style: { fontFamily: chartProps.themeOverride.fonts.major },
  enter: fade({ by: "category", duration: 100 }),
  groups: [
    {
      kind: "bubble",
      data: { kind: "xy" },
      series: [
        { name: "Observed", x: [1, 2, 3], y: [2, null, 4], size: [2, 4, 6] },
      ],
    },
  ],
} as const;
const radar = {
  ...frames,
  name: "Ranges",
  style: {
    ...chartProps.style,
    fontFamily: chartProps.themeOverride.fonts.major,
  },
  enter: fade({ by: "categoryElements", duration: 100 }),
  groups: [
    {
      kind: "radar",
      markers: true,
      data: { kind: "shared-categories", categories: ["A", "B", "C"] },
      series: [
        { name: "Start", values: [1, 2, 3] },
        { name: "End", values: [3, null, 4] },
      ],
    },
  ],
} as const;

function assertEditableChart(validation: ValidationResult) {
  assert.equal(
    validation.profile.schemaValidator.package,
    "@ooxml-tools/validate",
  );
  assert.deepEqual(validation.errors, []);
  const outer = validation.slides[0]?.objects[0];
  assert.equal(outer?.kind, "group");
  assert.deepEqual(
    outer.members?.map(({ name }) => name),
    ["Marker", "Quarterly results"],
  );
  const native = outer.members?.[1];
  assert.deepEqual(native?.boxEmu, {
    x: 428625,
    y: 285750,
    width: 3048000,
    height: 1905000,
  });
  const fileChart = native?.chart;
  assert.ok(fileChart);
  assert.equal(fileChart.themeOverride?.fonts.major, "Jost*");
  assert.equal(fileChart.colorMapOverride?.["accent1"], "accent2");
  assert.deepEqual(
    fileChart.series.map(({ name, values }) => [name, values]),
    [["Revenue", seriesValues]],
  );
  assert.deepEqual(fileChart.embeddedWorkbook?.categories, categories);
  assert.deepEqual(
    fileChart.embeddedWorkbook?.series.map(({ name, values }) => [
      name,
      values,
    ]),
    [["Revenue", seriesValues]],
  );
  const bubble = validation.slides[1]?.objects[0];
  assert.deepEqual(bubble?.placeholder, { type: "chart", idx: 12 });
  assert.deepEqual(bubble.chart?.types, ["bubbleChart"]);
  assert.deepEqual(bubble.chart?.embeddedWorkbook?.series[0]?.y, [2, null, 4]);
  const grouped = validation.slides[2]?.objects[0]?.members?.[0];
  assert.deepEqual(grouped?.chart?.types, ["radarChart"]);
  assert.deepEqual(
    grouped?.chart?.embeddedWorkbook?.series.map((s) => s.name),
    ["Start", "End"],
  );
  for (const [page, expected] of [
    [
      1,
      [
        ["gridLegend", -3, -3],
        ["category", -4, 0],
        ["category", -4, 1],
        ["category", -4, 2],
      ],
    ],
    [
      2,
      [
        ["gridLegend", -3, -3],
        ["ptInCategory", 0, 0],
        ["ptInCategory", 1, 0],
        ["ptInCategory", 0, 1],
        ["ptInCategory", 1, 1],
        ["ptInCategory", 0, 2],
        ["ptInCategory", 1, 2],
      ],
    ],
  ] as const) {
    const effects = validation.slides[page]?.animations?.[0]?.effects;
    assert.deepEqual(
      effects?.map(({ targetRange: r }) =>
        r?.type === "chart" ? [r.step, r.seriesIndex, r.categoryIndex] : r,
      ),
      expected,
    );
  }
}

async function assertPreview(input: Parameters<typeof preview>[0]) {
  const rendered = await preview(input);
  assert.deepEqual(rendered.pages[0]?.errors, []);
  for (const page of rendered.pages.slice(1)) {
    assert.deepEqual(page.errors, []);
    assert.match(page.svg ?? "", /<linearGradient/u);
  }
  const pngRendered = await previewPng(input);
  const png = pngRendered.pages[0]?.png;
  assert.ok(png);
  const { data, width } = decodePng(png);
  const pixel = (x: number, y: number) => [
    ...data.subarray((y * width + x) * 4, (y * width + x) * 4 + 4),
  ];
  assert.deepEqual(pixel(25, 35), [79, 129, 189, 255]);
  assert.deepEqual(pixel(260, 100), [50, 112, 81, 255]);

  // The two lines of the point label occupy separate bands inside the chart.
  for (const [top, bottom] of [
    [110, 140],
    [145, 175],
  ] as const) {
    let labelPixels = 0;
    for (let y = top; y < bottom; y++) {
      for (let x = 210; x < 325; x++) {
        const [r, g, b] = pixel(x, y);
        if (r === 177 && g === 29 && b === 96) labelPixels++;
      }
    }
    assert.ok(
      labelPixels > 20,
      `Expected label ink between y=${top} and y=${bottom}`,
    );
  }
  assert.ok(
    rendered.report.fonts.some(
      ({ family, weight, hasResource, paths }) =>
        family === "Jost*" &&
        weight === 400 &&
        hasResource &&
        paths.some((path) => path.endsWith("/chart[2]")),
    ),
  );
}

async function importGroupedChart(pptx: Uint8Array) {
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const page = imported.document.children.find(({ type }) => type === "slide");
  assert.ok(page instanceof CommonNode);
  const parent = page.children[0];
  assert.ok(parent instanceof CommonNode);
  assert.equal(parent?.type, "group");
  assert.deepEqual(
    parent.children.map(({ type }) => type),
    ["shape", "chart"],
  );
  const member = parent.children[1];
  assert.ok(member instanceof CommonNode);
  const props = member.props as ChartProps;
  assert.deepEqual({ ...props.plotArea?.layout }, chartProps.plotArea.layout);
  const column = props.groups[0];
  assert.equal(column?.kind, "column");
  const label = column.series[0]?.points?.[1]?.dataLabels;
  assert.ok(label);
  assert.equal(label.text, labelText);
  return imported.document;
}

it("preserves chart styles and native animation targets in groups and layout placeholders across authoring and source targets", async () => {
  const fromVanilla = deck({ width: 380, height: 260 }).append(
    slideMaster({ id: "master", name: "Master" }).append(slideLayout(layout)),
    slide({ id: "results" }).append(
      group({ name: "Results" }).append(shape(marker), chart(chartProps)),
    ),
    slide({ id: "bubbles", layout, placeholders: { plot: chart(bubbles) } }),
    slide({ id: "ranges" }).append(
      group({ name: "Polar" }).append(chart(radar)),
    ),
  );
  const fromJsx = (
    <Deck width={380} height={260}>
      <SlideMaster id="master" name="Master">
        <SlideLayout layout={layout} />
      </SlideMaster>
      <Slide id="results">
        <Group name="Results">
          <Shape {...marker} />
          <Chart {...chartProps} />
        </Group>
      </Slide>
      <Slide
        id="bubbles"
        layout={layout}
        placeholders={{ plot: <Chart {...bubbles} /> }}
      />
      <Slide id="ranges">
        <Group name="Polar">
          <Chart {...radar} />
        </Group>
      </Slide>
    </Deck>
  );
  const cases = [];
  const rebuiltPackages: Uint8Array[] = [];
  for (const [scenarioId, authored] of [
    ["group-chart-vanilla", fromVanilla],
    ["group-chart-jsx", fromJsx],
  ] as const) {
    await assertPreview(authored);
    const { pptx } = await emit(await resolve(authored), {
      embedFonts: "full",
    });
    assertEditableChart(await validatePptx(pptx));
    const imported = await importGroupedChart(pptx);
    await assertPreview(imported);

    for (const target of ["vanilla", "react"] as const) {
      cases.push({
        scenarioId,
        originLabel: "roundtrip-imported" as const,
        result: codegen(imported, { target }),
        assertRebuilt(validation: ValidationResult, rebuilt: Uint8Array) {
          assertEditableChart(validation);
          rebuiltPackages.push(rebuilt);
        },
      });
    }
  }
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    cases,
    ["group-chart-vanilla", "group-chart-jsx"],
    "roundtrip-imported",
  );
  assert.equal(batch.typecheckedCaseCount, 4);
  assert.equal(batch.relocatedRebuildCount, 4);
  for (const rebuilt of rebuiltPackages) {
    await importGroupedChart(rebuilt);
  }
}, 60_000);
