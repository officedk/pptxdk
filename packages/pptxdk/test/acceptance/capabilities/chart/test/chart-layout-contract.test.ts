import { readFileSync } from "node:fs";

import { build, codegen, importPptx, resolve } from "@officedk/pptxdk";
import { paint } from "@officedk/pptxdk/preview";
import {
  chart,
  CommonNode,
  deck,
  font,
  slide,
  type ChartAuthorProps,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";

import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const column = {
  style: { width: 520, height: 280 },
  groups: [
    {
      kind: "column",
      data: { kind: "shared-categories", categories: ["A", "B"] },
      series: [{ name: "Series", values: [4, 8] }],
    },
  ],
} satisfies ChartAuthorProps;

const jost = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

function plotBounds(svg: string | undefined) {
  const rect =
    /<rect x="([^"]+)" y="([^"]+)" width="([^"]+)" height="([^"]+)" fill="#123ABC"/iu.exec(
      svg ?? "",
    );
  expect(rect).not.toBeNull();
  return {
    x: Number(rect?.[1]),
    y: Number(rect?.[2]),
    width: Number(rect?.[3]),
    height: Number(rect?.[4]),
  };
}

function expectChartOverlays(pptx: Uint8Array, expected: readonly number[]) {
  const parts = unzipSync(pptx);
  for (const [index, overlay] of expected.entries()) {
    const xml = strFromU8(parts[`ppt/charts/chart${index + 1}.xml`]!);
    for (const frame of ["title", "legend"]) {
      const frameXml = new RegExp(`<c:${frame}>.*?</c:${frame}>`, "su").exec(
        xml,
      )?.[0];
      expect(frameXml).toContain(`<c:overlay val="${overlay}"/>`);
    }
  }
}

it("writes the title and legend overlay contract explicitly", async () => {
  const document = deck({ width: 640, height: 360 }).append(
    slide({ id: "default" }).append(
      chart({ ...column, title: "Sales", legend: "bottom" }),
    ),
    slide({ id: "overlaid" }).append(
      chart({
        ...column,
        title: { text: "Sales", overlay: true },
        legend: { position: "bottom", overlay: true },
      }),
    ),
  );
  const { pptx } = await build(document);
  expect((await validatePptx(pptx)).errors).toEqual([]);
  expectChartOverlays(pptx, [0, 1]);
});

it("recovers external title and legend overlays through both source targets", async () => {
  const modernStyle = (value: number) =>
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><mc:Choice Requires="c14"><c14:style val="${value}"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>`;
  const cases = [
    { style: "", overlay: "", expected: 1 },
    { style: '<c:style val="2"/>', overlay: "", expected: 1 },
    { style: modernStyle(101), overlay: "", expected: 0 },
    {
      style:
        '<c14:style xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" val="102"/>',
      overlay: "",
      expected: 0,
    },
    { style: modernStyle(100), overlay: "", expected: 1 },
    { style: modernStyle(101), overlay: "<c:overlay/>", expected: 1 },
    { style: "", overlay: '<c:overlay val="0"/>', expected: 0 },
    { style: modernStyle(101), overlay: '<c:overlay val="1"/>', expected: 1 },
  ];
  const document = deck({ width: 640, height: 360 }).append(
    ...cases.map((_, index) =>
      slide({ id: `chart-${index}` }).append(
        chart({ ...column, title: "Sales", legend: "bottom" }),
      ),
    ),
  );
  const { pptx } = await build(document);
  const parts = unzipSync(pptx);
  for (const [index, { style, overlay }] of cases.entries()) {
    const path = `ppt/charts/chart${index + 1}.xml`;
    const xml = strFromU8(parts[path]!);
    parts[path] = strToU8(
      xml
        .replace("<c:chart>", `${style}<c:chart>`)
        .replaceAll('<c:overlay val="0"/>', overlay),
    );
  }
  const imported = await importPptx(zipSync(parts));
  expect(imported.report.diagnostics).toEqual([]);
  const expected = cases.map((item) => item.expected);
  const charts = imported.document.children.flatMap((node) =>
    node instanceof CommonNode && node.kind === "slide"
      ? node.children.filter(
          (child): child is CommonNode =>
            child instanceof CommonNode && child.kind === "chart",
        )
      : [],
  );
  expect(charts).toHaveLength(cases.length);
  for (const [index, node] of charts.entries()) {
    const { title, legend } = node.props as unknown as ChartAuthorProps;
    const overlay = expected[index] === 1 ? true : undefined;
    expect(typeof title === "object" ? title.overlay : undefined).toBe(overlay);
    expect(typeof legend === "object" ? legend.overlay : undefined).toBe(
      overlay,
    );
  }
  const rebuilt = await build(imported.document);
  expect((await validatePptx(rebuilt.pptx)).errors).toEqual([]);
  expectChartOverlays(rebuilt.pptx, expected);

  const scenarioId = "chart-external-overlays";
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId,
      originLabel: "roundtrip-imported",
      result: codegen(imported.document, { target }),
      assertRebuilt: (validation, pptx) => {
        expect(validation.errors).toEqual([]);
        expectChartOverlays(pptx, expected);
      },
    })),
    [scenarioId],
    "roundtrip-imported",
  );
});

it("keeps the plot width when the left and right vertical titles gain explicit rotations on import", async () => {
  const document = deck({ width: 640, height: 360 }).append(
    slide({ id: "dual-axis" }).append(
      chart({
        style: { width: 520, height: 280, fontFamily: jost, fontSize: 16 },
        plotArea: { fill: "#123ABC" },
        legend: false,
        axes: {
          period: { kind: "category", title: "Quarter" },
          revenue: {
            kind: "value",
            position: "left",
            title: "Annual revenue in millions",
          },
          margin: {
            kind: "value",
            position: "right",
            title: {
              text: "Operating margin by quarter",
              style: { rotation: 90 },
            },
          },
        },
        groups: [
          {
            kind: "column",
            axes: { category: "period", value: "revenue" },
            data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
            series: [{ name: "Revenue", values: [4, 8] }],
          },
          {
            kind: "line",
            axes: { category: "period", value: "margin" },
            data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
            series: [{ name: "Margin", values: [2, 3] }],
          },
        ],
      }),
    ),
  );
  const { pptx } = await build(document, { embedFonts: "full" });
  expect((await validatePptx(pptx)).errors).toEqual([]);
  const imported = await importPptx(pptx);
  expect(imported.report.diagnostics).toEqual([]);
  const direct = (await paint(await resolve(document))).pages[0]!;
  const restored = (await paint(await resolve(imported.document))).pages[0]!;
  expect(direct.errors).toEqual([]);
  expect(restored.errors).toEqual([]);
  expect(restored.svg).toContain('transform="rotate(-90 ');
  expect(restored.svg).toContain('transform="rotate(90 ');
  const directPlot = plotBounds(direct.svg);
  const restoredPlot = plotBounds(restored.svg);
  expect(directPlot.width).toBeGreaterThan(350);
  expect(restoredPlot.x).toBeCloseTo(directPlot.x, 1);
  expect(restoredPlot.width).toBeCloseTo(directPlot.width, 1);
});

it("reserves only the overflow of outside-end column labels past the plot edges", async () => {
  const document = deck({ width: 640, height: 360 }).append(
    ...[20, 8.5, 8].flatMap((limit) =>
      [false, true].map((labels) =>
        slide({ id: `columns-${limit}-${labels}` }).append(
          chart({
            style: { width: 520, height: 280, fontFamily: jost, fontSize: 16 },
            plotArea: { fill: "#123ABC" },
            legend: false,
            axes: {
              period: { kind: "category", tickLabelPosition: "none" },
              sales: {
                kind: "value",
                min: -limit,
                max: limit,
                tickLabelPosition: "none",
              },
            },
            groups: [
              {
                kind: "column",
                axes: { category: "period", value: "sales" },
                data: { kind: "shared-categories", categories: ["A", "B"] },
                dataLabels: labels
                  ? { position: "outsideEnd", value: true }
                  : false,
                series: [{ name: "Sales", values: [8, -8] }],
              },
            ],
          }),
        ),
      ),
    ),
  );
  const pages = (await paint(await resolve(document))).pages;
  const bounds = pages.map(({ svg, errors }) => {
    expect(errors).toEqual([]);
    return plotBounds(svg);
  });
  expect(bounds[1]).toEqual(bounds[0]);
  const partial = bounds[3]!.y - bounds[2]!.y;
  const flush = bounds[5]!.y - bounds[4]!.y;
  expect(partial).toBeGreaterThan(0);
  expect(flush).toBeGreaterThan(partial);
  expect(bounds[5]!.y + bounds[5]!.height).toBeLessThan(
    bounds[4]!.y + bounds[4]!.height,
  );
});

it("scales the plot inset and tick-label gaps with the chart and axis font sizes", async () => {
  const document = deck({ width: 640, height: 360 }).append(
    ...[12, 24].flatMap((fontSize) =>
      [100, 200].map((labelOffset) =>
        slide({ id: `spacing-${fontSize}-${labelOffset}` }).append(
          chart({
            style: { width: 520, height: 360, fontFamily: jost, fontSize: 16 },
            plotArea: { fill: "#123ABC" },
            legend: false,
            axes: {
              period: {
                kind: "category",
                labelOffset,
                style: { fontSize, color: "#C13554" },
              },
              sales: {
                kind: "value",
                min: 0,
                max: 8,
                majorUnit: 8,
                style: { fontSize, color: "#4F879C" },
              },
            },
            groups: [
              {
                kind: "column",
                axes: { category: "period", value: "sales" },
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "Sales", values: [4, 8] }],
              },
            ],
          }),
        ),
      ),
    ),
  );
  const pages = (await paint(await resolve(document))).pages;
  const metrics = pages.map(({ svg, errors }) => {
    expect(errors).toEqual([]);
    const plot = plotBounds(svg);
    const category = /fill="#C13554"[^>]*translate\([^ ]+ ([^)]+)/iu.exec(
      svg ?? "",
    );
    const value = /fill="#4F879C"[^>]*translate\(([^ ]+) /iu.exec(svg ?? "");
    expect(category).not.toBeNull();
    expect(value).not.toBeNull();
    return {
      categoryGap: Number(category?.[1]) - plot.y - plot.height,
      valueGap: plot.x - Number(value?.[1]),
    };
  });
  const smallOffset = metrics[1]!.categoryGap - metrics[0]!.categoryGap;
  const largeOffset = metrics[3]!.categoryGap - metrics[2]!.categoryGap;
  expect(smallOffset).toBeGreaterThan(0);
  expect(largeOffset).toBeCloseTo(smallOffset * 2, 3);
  expect(metrics[2]!.valueGap).toBeCloseTo(metrics[0]!.valueGap * 2, 3);

  const noTicks = deck({ width: 640, height: 360 }).append(
    ...[12, 24].map((fontSize) =>
      slide({ id: `inset-${fontSize}` }).append(
        chart({
          ...column,
          style: { width: 520, height: 280, fontFamily: jost, fontSize },
          plotArea: { fill: "#123ABC" },
          legend: false,
          axes: {
            category: { kind: "category", tickLabelPosition: "none" },
            value: { kind: "value", tickLabelPosition: "none" },
          },
        }),
      ),
    ),
  );
  const insets = (await paint(await resolve(noTicks))).pages.map(({ svg }) =>
    plotBounds(svg),
  );
  expect(insets[1]!.x).toBeGreaterThan(insets[0]!.x);
  expect(insets[1]!.y).toBeGreaterThan(insets[0]!.y);
});
