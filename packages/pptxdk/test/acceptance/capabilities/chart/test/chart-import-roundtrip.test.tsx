import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import {
  type ChartDataLabelOverride,
  type ChartFrameLayout,
  type ChartNode,
  type ChartGroup,
  type ChartProps,
  type DoughnutChartGroup,
  type IndependentCategoryData,
} from "@pptxdk/core/capabilities/chart";
import {
  chart,
  deck,
  font,
  paragraph,
  slide,
  span,
  text,
} from "@pptxdk/core/document";
import type { CommonContainer } from "@pptxdk/core/kernel";
import {
  BuildError,
  CommonNode,
  DeckContainer,
  defineTheme,
  isTheme,
} from "@pptxdk/core/kernel";
import { createCodegen, createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import { createImporter } from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { DOMParser } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { paint } from "../../../adapters.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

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

const resolveDocument = createResolver(documentCapabilities);
const importPptx = createImporter(documentCapabilities);

async function buildChartDeck(
  props: ChartProps,
  options?: Parameters<typeof emit>[1],
): Promise<Uint8Array> {
  const doc = deck({ width: 640, height: 360 }).append(
    slide({ id: "s1" }).append(chart(props)),
  );
  const resolution = await resolveDocument(doc);
  return (await emit(resolution, options)).pptx;
}

function slideAt(document: CommonNode, index: number): CommonContainer {
  const container = document as CommonContainer;
  const slides = container.children.filter(
    (c) => "kind" in c && c.kind === "slide",
  );
  return slides[index] as CommonContainer;
}

function seriesOf(group: ChartGroup | undefined) {
  assert.ok(group && "series" in group);
  return group.series;
}

function chartAt(
  document: CommonNode,
  slideIndex: number,
): {
  readonly node: ChartNode;
  readonly props: ChartProps;
} {
  const node = slideAt(document, slideIndex).children.find(
    (c) => "kind" in c && c.kind === "chart",
  ) as ChartNode;
  return { node, props: node.props as unknown as ChartProps };
}

it("writes and recovers a styled native data table for a column chart", async () => {
  const table = {
    showHorzBorder: true,
    showVertBorder: false,
    showOutline: true,
    showKeys: true,
    line: { color: "#225588" },
    style: { fontSize: 13 },
  } as const;
  const parts = unzipSync(
    await buildChartDeck({
      dataTable: table,
      style: { width: 600, height: 320 },
      groups: [
        {
          kind: "column",
          stacking: "stacked",
          seriesLines: { color: "#617923" },
          data: { kind: "shared-categories", categories: ["Jan", "Feb"] },
          series: [{ name: "Sold", values: [4, null] }],
        },
      ],
    }),
  );
  const path = "ppt/charts/chart1.xml";
  const xml = strFromU8(parts[path]!);
  assert.match(
    xml,
    /<c:dTable>.*?<c:showHorzBorder val="1".*?<c:showVertBorder val="0".*?<c:showOutline val="1".*?<c:showKeys val="1".*?<c:spPr>.*?<c:txPr>/su,
  );
  const imported = await importPptx(zipSync(parts));
  const restored = chartAt(imported.document, 0).props.dataTable;
  assert.ok(restored && typeof restored === "object");
  assert.equal(restored.showVertBorder, false);
  assert.equal(restored.line?.color, table.line.color);
  assert.equal(restored.style?.fontSize, "9.75pt");
  const horizontal = await importPptx(
    zipSync({
      ...parts,
      [path]: strToU8(xml.replace('barDir val="col"', 'barDir val="bar"')),
    }),
  );
  const rejected = chartAt(horizontal.document, 0).props;
  const surviving = rejected.groups[0];
  assert.ok(
    surviving?.kind === "bar" &&
      surviving.stacking === "stacked" &&
      typeof surviving.seriesLines === "object",
  );
  assert.equal(surviving.seriesLines.color, "#617923");
  assert.equal(rejected.dataTable, undefined);
  assert.ok(
    horizontal.report.diagnostics.some(
      (d) =>
        d.code === "unsupported-mechanism" &&
        d.localName === "dTable" &&
        d.disposition === "omitted",
    ),
  );
});

it("paints table borders and styled cells below a date chart", async () => {
  const resolution = await resolveDocument(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "calendar" }).append(
        chart({
          style: { width: 600, height: 320, fontFamily: jostFont },
          legend: false,
          dataTable: {
            showKeys: true,
            line: { color: "#8153A2" },
            style: { color: "#1C735A" },
          },
          axes: { day: { kind: "date" }, value: { kind: "value" } },
          groups: [
            {
              kind: "line",
              axes: { category: "day", value: "value" },
              data: {
                kind: "date-categories",
                dates: ["2024-01-01", "2024-01-03", "2024-01-09"],
              },
              series: [{ name: "Revenue", values: [2, null, 13] }],
            },
          ],
        }),
      ),
    ),
  );
  const page = (await paint(resolution)).pages[0]!;
  assert.deepEqual(page.errors, []);
  assert.match(page.svg ?? "", /stroke="#8153A2"/iu);
  assert.match(page.svg ?? "", /fill="#1C735A"/iu);
});

it("preserves native group analysis lines and independent up/down paints", async () => {
  const data = {
    kind: "shared-categories",
    categories: ["A", "B", "C"],
  } as const;
  const axes = { category: "period", value: "measure" } as const;
  const groups = [
    {
      kind: "line",
      axes,
      data,
      series: [
        { name: "Start", values: [2, 4, null] },
        { name: "Middle", values: [8, 2, 1] },
        { name: "End", values: [5, 1, 3] },
      ],
      dropLines: { color: "#21A070" },
      hiLowLines: { color: "#7812B4" },
      upDownBars: {
        gapWidth: 219,
        up: { fill: "#AA7121", border: "none" },
        down: { fill: "#184FBA", border: { color: "#7812B4" } },
      },
    },
    {
      kind: "area",
      axes,
      data,
      series: [{ name: "Fill", values: [1, 2, 3] }],
      dropLines: true,
    },
    {
      kind: "column",
      axes,
      stacking: "stacked",
      data,
      series: [
        { name: "One", values: [2, 3, 1] },
        { name: "Two", values: [3, 2, 1] },
      ],
      seriesLines: { color: "#7122A1" },
    },
  ] as const;
  const parts = unzipSync(
    await buildChartDeck({
      style: { width: 600, height: 320 },
      axes: { period: { kind: "category" }, measure: { kind: "value" } },
      groups,
    }),
  );
  const doc = deck({ width: 640, height: 360 }).append(
    slide({ id: "group-lines" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        axes: { period: { kind: "category" }, measure: { kind: "value" } },
        groups,
      }),
    ),
  );
  const svg = (await paint(await resolveDocument(doc))).pages[0]?.svg ?? "";
  for (const hex of ["#21A070", "#7812B4", "#AA7121", "#184FBA", "#7122A1"])
    assert.ok(svg.includes(hex), hex);
  const xml = strFromU8(parts["ppt/charts/chart1.xml"]!);
  assert.match(
    xml,
    /<c:lineChart>.*?<c:dropLines>.*?<c:hiLowLines>.*?<c:upDownBars><c:gapWidth val="219".*?<c:upBars>.*?<c:downBars>.*?<c:marker/su,
  );
  assert.match(xml, /<c:areaChart>.*?<c:dropLines\/>.*?<c:axId/su);
  assert.match(xml, /<c:barChart>.*?<c:serLines>.*?<c:axId/su);
  const restored = await importPptx(zipSync(parts));
  const result = chartAt(restored.document, 0).props.groups;
  const line = result[0];
  assert.ok(line?.kind === "line" && typeof line.upDownBars === "object");
  assert.equal(line.upDownBars.gapWidth, 219);
  assert.equal(line.upDownBars.up?.border, "none");
  assert.equal(line.upDownBars.down?.fill, "#184FBA");
  const columns = result[2];
  assert.ok(
    columns?.kind === "column" &&
      columns.stacking === "stacked" &&
      typeof columns.seriesLines === "object",
  );
  assert.equal(columns.seriesLines.color, "#7122A1");
});

it("writes editable Excel serial dates in the category cache and workbook", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    axes: {
      day: { kind: "date", min: "1900-02-28", max: "2011-07-05" },
      value: { kind: "value" },
    },
    groups: [
      {
        kind: "line",
        axes: { category: "day", value: "value" },
        data: {
          kind: "date-categories",
          dates: ["1900-02-28", "1900-03-01", "2011-07-05"],
        },
        series: [{ name: "Count", values: [1, 2, 3] }],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const xml = strFromU8(parts["ppt/charts/chart1.xml"]!);
  assert.match(xml, /<c:dateAx>/u);
  assert.match(xml, /<c:min val="59"/u);
  const category = xml.match(/<c:cat>(.*?)<\/c:cat>/su)?.[1] ?? "";
  assert.match(category, /<c:numRef>/u);
  assert.deepEqual(
    [...category.matchAll(/<c:v>(\d+)<\/c:v>/gu)].map((match) => match[1]),
    ["59", "61", "40729"],
  );
  assert.deepEqual((await validatePptx(pptx)).errors, []);
  const report = await importPptx(
    zipSync({
      ...parts,
      "ppt/charts/chart1.xml": strToU8(
        xml.replace("<c:v>61</c:v>", "<c:v>61.75</c:v>"),
      ),
    }),
  );
  const props = chartAt(report.document, 0).props;
  assert.deepEqual(
    { ...props.groups[0]?.data },
    {
      kind: "date-categories",
      dates: ["1900-02-28", "1900-03-01", "2011-07-05"],
    },
  );
  assert.ok(
    report.report.diagnostics.some(
      (item) =>
        item.disposition === "recovered" &&
        "rawValue" in item &&
        item.rawValue === "61.75",
    ),
  );
  const fractionalBounds = await importPptx(
    zipSync({
      ...parts,
      "ppt/charts/chart1.xml": strToU8(
        xml
          .replace('<c:min val="59"', '<c:min val="59.5"')
          .replace("<c:v>61</c:v>", "<c:v>60</c:v>"),
      ),
    }),
  );
  const recovered = chartAt(fractionalBounds.document, 0).props;
  const firstSeries = seriesOf(recovered.groups[0])[0];
  assert.deepEqual(
    { ...recovered.groups[0]?.data },
    { kind: "date-categories", dates: ["1900-02-28", "2011-07-05"] },
  );
  assert.deepEqual(
    firstSeries && "values" in firstSeries ? firstSeries.values : undefined,
    [1, 3],
  );
  for (const raw of ["59.5", "60"])
    assert.ok(
      fractionalBounds.report.diagnostics.some(
        (item) =>
          item.disposition === "recovered" &&
          "rawValue" in item &&
          item.rawValue === raw,
      ),
      raw,
    );
  const embedded = Object.keys(parts).find((key) => key.endsWith(".xlsx"))!;
  const sheet = strFromU8(
    unzipSync(parts[embedded]!)["xl/worksheets/sheet1.xml"]!,
  );
  for (const [row, serial] of [
    [2, 59],
    [3, 61],
    [4, 40729],
  ]) {
    assert.match(
      sheet,
      new RegExp(`<c r="A${row}"[^>]*><v>${serial}</v></c>`, "u"),
    );
  }
});

it("recovers date-axis categories from the embedded workbook when c:numCache is omitted and passes dual-target codegen", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    axes: {
      day: { kind: "date", baseUnit: "days" },
      value: { kind: "value" },
    },
    groups: [
      {
        kind: "line",
        axes: { category: "day", value: "value" },
        data: {
          kind: "date-categories",
          dates: ["1900-02-28", "1900-03-01", "2025-01-01"],
        },
        series: [{ name: "Count", values: [1, 2, 3] }],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const chartPath = "ppt/charts/chart1.xml";
  const originalChartXml = strFromU8(parts[chartPath]!);
  const cachelessChartXml = originalChartXml.replace(
    /(<c:cat><c:numRef><c:f>[^<]*<\/c:f>)<c:numCache>.*?<\/c:numCache>(<\/c:numRef><\/c:cat>)/su,
    "$1$2",
  );
  assert.notEqual(cachelessChartXml, originalChartXml);

  // 1. Standard Sheet1!$A$2:$A$4 with omitted c:numCache recovers date-categories and passes vanilla/react codegen + rebuild.
  const recovered = await importPptx(
    zipSync({ ...parts, [chartPath]: strToU8(cachelessChartXml) }),
  );
  const recoveredChart = chartAt(recovered.document, 0).props;
  assert.deepEqual(
    { ...recoveredChart.groups[0]?.data },
    {
      kind: "date-categories",
      dates: ["1900-02-28", "1900-03-01", "2025-01-01"],
    },
  );
  const codegen = createCodegen(documentCapabilities);
  const generated = (["vanilla", "react"] as const).map((target) => ({
    scenarioId: "date-axis-workbook-fallback",
    originLabel: "roundtrip-imported" as const,
    result: codegen(recovered.document, { target }),
    assertRebuilt: (validation: Awaited<ReturnType<typeof validatePptx>>) => {
      assert.deepEqual(validation.errors, []);
      assert.deepEqual(
        validation.slides[0]?.objects[0]?.chart?.series[0]?.categories,
        ["59", "61", "45658"],
      );
      assert.deepEqual(
        validation.slides[0]?.objects[0]?.chart?.series[0]?.values,
        [1, 2, 3],
      );
    },
  }));
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    generated,
    ["date-axis-workbook-fallback"],
    "roundtrip-imported",
  );
  assert.equal(batch.relocatedRebuildCount, 2);

  // 2. Quoted sheet name with space, horizontal row range without $ anchors, ignored non-numeric cells, and fractional serial truncation.
  const embeddedPath = Object.keys(parts).find((k) => k.endsWith(".xlsx"))!;
  const wbParts = unzipSync(parts[embeddedPath]!);
  const quotedChartXml = cachelessChartXml.replace(
    /<c:f>Sheet1!\$A\$2:\$A\$4<\/c:f>/u,
    "<c:f>'My Dates'!B2:E2</c:f>",
  );
  const updatedWorkbookXml = strFromU8(wbParts["xl/workbook.xml"]!).replace(
    'name="Sheet1"',
    'name="My Dates"',
  );
  const customSheetXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    "<sheetData>" +
    '<row r="2">' +
    '<c r="B2"><v>45658</v></c>' +
    '<c r="C2" t="e"><v>#N/A</v></c>' +
    '<c r="D2" t="s"><v>0</v></c>' +
    '<c r="E2"><v>45660.5</v></c>' +
    "</row>" +
    "</sheetData>" +
    "</worksheet>";
  const customImported = await importPptx(
    zipSync({
      ...parts,
      [chartPath]: strToU8(quotedChartXml),
      [embeddedPath]: zipSync({
        ...wbParts,
        "xl/workbook.xml": strToU8(updatedWorkbookXml),
        "xl/worksheets/sheet1.xml": strToU8(customSheetXml),
      }),
    }),
  );
  const customChart = chartAt(customImported.document, 0).props;
  assert.deepEqual(
    { ...customChart.groups[0]?.data },
    { kind: "date-categories", dates: ["2025-01-01", "2025-01-03"] },
  );
  assert.ok(
    customImported.report.diagnostics.some(
      (d) =>
        d.disposition === "recovered" &&
        "rawValue" in d &&
        d.rawValue === "45660.5",
    ),
  );

  // 3. When neither c:numCache nor embedded workbook provides valid numeric dates, omit the group with corrupt-part diagnostic.
  const nonNumericSheetXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    "<sheetData>" +
    '<row r="2"><c r="A2" t="s"><v>0</v></c></row>' +
    '<row r="3"><c r="A3" t="str"><v>45659</v></c></row>' +
    '<row r="4"><c r="A4" t="b"><v>1</v></c></row>' +
    "</sheetData>" +
    "</worksheet>";
  const invalidImported = await importPptx(
    zipSync({
      ...parts,
      [chartPath]: strToU8(cachelessChartXml),
      [embeddedPath]: zipSync({
        ...wbParts,
        "xl/worksheets/sheet1.xml": strToU8(nonNumericSheetXml),
      }),
    }),
  );
  assert.ok(
    !slideAt(invalidImported.document, 0).children.some(
      (node) => "kind" in node && node.kind === "chart",
    ),
  );
  assert.ok(
    invalidImported.report.diagnostics.some(
      (d) =>
        d.code === "corrupt-part" &&
        d.category === "corrupt-input" &&
        d.disposition === "omitted" &&
        d.location.part === chartPath &&
        d.location.xpath === "/c:chartSpace/c:chart/c:plotArea/c:lineChart",
    ),
  );

  // 4. date1904 offset + empty c:numCache (<c:ptCount val="0"/>) also falls back to embedded workbook serials.
  const date1904Xml = originalChartXml
    .replace('<c:date1904 val="0"/>', '<c:date1904 val="1"/>')
    .replace(
      /(<c:cat><c:numRef><c:f>[^<]*<\/c:f>)<c:numCache>.*?<\/c:numCache>(<\/c:numRef><\/c:cat>)/su,
      '$1<c:numCache><c:ptCount val="0"/></c:numCache>$2',
    );
  assert.ok(date1904Xml.includes('<c:date1904 val="1"/>'));
  const date1904Sheet =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    "<sheetData>" +
    '<row r="2"><c r="A2"><v>44196</v></c></row>' +
    '<row r="3"><c r="A3"><v>44197</v></c></row>' +
    '<row r="4"><c r="A4"><v>44198</v></c></row>' +
    "</sheetData>" +
    "</worksheet>";
  const date1904Imported = await importPptx(
    zipSync({
      ...parts,
      [chartPath]: strToU8(date1904Xml),
      [embeddedPath]: zipSync({
        ...wbParts,
        "xl/worksheets/sheet1.xml": strToU8(date1904Sheet),
      }),
    }),
  );
  assert.deepEqual(
    { ...chartAt(date1904Imported.document, 0).props.groups[0]?.data },
    {
      kind: "date-categories",
      dates: ["2025-01-01", "2025-01-02", "2025-01-03"],
    },
  );

  // 5. Damaged embedded workbook never breaks a chart that has valid c:numCache.
  const damagedWbWithCache = await importPptx(
    zipSync({
      ...parts,
      [embeddedPath]: strToU8("not-a-valid-zip"),
    }),
  );
  assert.deepEqual(
    { ...chartAt(damagedWbWithCache.document, 0).props.groups[0]?.data },
    {
      kind: "date-categories",
      dates: ["1900-02-28", "1900-03-01", "2025-01-01"],
    },
  );
});

it("rejects impossible ISO calendar days during resolve", async () => {
  for (const invalid of [
    "1900-02-29",
    "2023-02-29",
    "2024-04-31",
    "2024-13-01",
  ] as const) {
    await assert.rejects(
      buildChartDeck({
        style: { width: 400, height: 220 },
        axes: { day: { kind: "date" }, value: { kind: "value" } },
        groups: [
          {
            kind: "line",
            axes: { category: "day", value: "value" },
            data: { kind: "date-categories", dates: [invalid] },
            series: [{ name: "Count", values: [1] }],
          },
        ],
      }),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (issue) =>
            issue.code === "invalid-prop" &&
            issue.field === "groups.0.data.dates.0",
        ),
    );
  }
});

it("paints one calendar tick when a date interval is below numeric precision", async () => {
  const doc = deck({ width: 400, height: 240 }).append(
    slide({ id: "single-day" }).append(
      chart({
        style: { width: 360, height: 200, fontFamily: jostFont },
        axes: {
          day: {
            kind: "date",
            majorUnit: 1e-30,
            numberFormat: "d",
            style: { color: "#8362AB" },
          },
          value: { kind: "value" },
        },
        groups: [
          {
            kind: "line",
            axes: { category: "day", value: "value" },
            data: { kind: "date-categories", dates: ["2024-01-01"] },
            series: [{ name: "Count", values: [1] }],
          },
        ],
      }),
    ),
  );
  const preview = await paint(await resolveDocument(doc));
  assert.equal(
    [...(preview.pages[0]?.svg ?? "").matchAll(/<path [^>]*fill="#8362AB"/giu)]
      .length,
    1,
  );
});

it("spaces observations by elapsed calendar days and paints explicit axis text rotation", async () => {
  const node = chart({
    style: { width: 600, height: 320, fontFamily: jostFont },
    legend: false,
    axes: {
      day: {
        kind: "date",
        baseUnit: "days",
        majorUnit: 2,
        majorTimeUnit: "days",
        style: { rotation: 30 },
      },
      value: { kind: "value" },
    },
    groups: [
      {
        kind: "line",
        axes: { category: "day", value: "value" },
        data: {
          kind: "date-categories",
          dates: ["2024-01-01", "2024-01-02", "2024-01-11"],
        },
        series: [
          { name: "Count", values: [1, 1, 1], marker: { symbol: "circle" } },
        ],
      },
    ],
  });
  const resolved = await resolveDocument(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "dates" }).append(node),
    ),
  );
  const svg = (await paint(resolved)).pages[0]!.svg!;
  const centers = [...svg.matchAll(/<circle cx="([^"]+)"/gu)].map((m) =>
    Number(m[1]),
  );
  assert.equal(centers.length, 3);
  assert.ok(
    Math.abs((centers[2]! - centers[1]!) / (centers[1]! - centers[0]!) - 9) <
      0.001,
  );
  assert.match(svg, /rotate\(30 /u);
});

it("keeps automatic value-axis bounds tight for non-uniform date-axis trendline forecasts", async () => {
  const renderForecast = async (
    data: ChartProps["groups"][number]["data"],
    values: readonly number[],
    trendline: { readonly forward?: number; readonly backward?: number },
  ) => {
    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "date-forecast" }).append(
        chart({
          style: { width: 600, height: 320, fontFamily: jostFont },
          legend: false,
          axes: {
            category:
              data.kind === "date-categories"
                ? { kind: "date" }
                : { kind: "category" },
            value: { kind: "value" },
          },
          groups: [
            {
              kind: "line",
              axes: { category: "category", value: "value" },
              data,
              series: [
                {
                  name: "Trend",
                  values: [...values],
                  marker: { symbol: "circle" },
                  trendlines: [{ type: "linear", ...trendline }],
                },
              ],
            },
          ],
        } as ChartProps),
      ),
    );
    const svg = (await paint(await resolveDocument(doc))).pages[0]!.svg!;
    return [...svg.matchAll(/<circle [^>]*cy="([^"]+)"/gu)].map((m) =>
      Number(m[1]),
    );
  };

  const forwardYs = await renderForecast(
    { kind: "date-categories", dates: ["2025-01-01", "2026-01-01"] },
    [1, 2],
    { forward: 30 },
  );
  assert.equal(forwardYs.length, 2);
  // Forecast y(2026-01-31) ≈ 2.082 so the auto value axis stays <= 3 (span per unit >= 100px, vs ~5px when blown up to 32+).
  assert.ok(
    forwardYs[0]! - forwardYs[1]! > 100,
    `expected tight auto Y bounds for date forward forecast, got dy=${forwardYs[0]! - forwardYs[1]!}`,
  );

  const backwardYs = await renderForecast(
    { kind: "date-categories", dates: ["2025-01-01", "2026-01-01"] },
    [2, 1],
    { backward: 30 },
  );
  assert.equal(backwardYs.length, 2);
  assert.ok(
    backwardYs[1]! - backwardYs[0]! > 100,
    `expected tight auto Y bounds for date backward forecast, got dy=${backwardYs[1]! - backwardYs[0]!}`,
  );

  const categoryYs = await renderForecast(
    { kind: "shared-categories", categories: ["A", "B"] },
    [1, 2],
    { forward: 4 },
  );
  assert.equal(categoryYs.length, 2);
  // Uniform category forecast extends to x=6, y=6 so automatic Y bounds expand to >= 6 (dy <= 60px).
  assert.ok(
    categoryYs[0]! - categoryYs[1]! <= 60,
    `expected category forecast to expand auto Y bounds, got dy=${categoryYs[0]! - categoryYs[1]!}`,
  );
});

it("retains category intervals and native value display units across import", async () => {
  const props = {
    style: { width: 600, height: 320, fontFamily: jostFont },
    axes: {
      category: {
        kind: "category",
        style: { color: "#A91D47" },
        tickLabelSkip: 2,
        tickMarkSkip: 3,
        labelOffset: 125,
      },
      value: {
        kind: "value",
        style: { color: "#274DA6" },
        min: 1000,
        max: 4000,
        majorUnit: 1000,
        displayUnits: { unit: "thousands", title: "Thousands sold" },
        crossBetween: "midCategory",
      },
    },
    groups: [
      {
        kind: "column",
        data: { kind: "shared-categories", categories: ["A", "B", "C", "D"] },
        series: [{ name: "Sales", values: [1000, 2000, 3000, 4000] }],
      },
    ],
  } as const;
  const pptx = await buildChartDeck(props);
  const rendered = await paint(
    await resolveDocument(
      deck({ width: 640, height: 360 }).append(
        slide({ id: "units" }).append(chart(props)),
      ),
    ),
  );
  const svg = rendered.pages[0]?.svg ?? "";
  // Every other category label contributes one glyph. The value axis draws four scaled digits and the 13 non-space glyphs of its unit title.
  assert.equal([...svg.matchAll(/<path [^>]*fill="#A91D47"/giu)].length, 2);
  assert.equal([...svg.matchAll(/<path [^>]*fill="#274DA6"/giu)].length, 17);

  const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
  for (const fragment of [
    '<c:tickLblSkip val="2"',
    '<c:tickMarkSkip val="3"',
    '<c:lblOffset val="125"',
    '<c:crossBetween val="midCat"',
    '<c:builtInUnit val="thousands"',
    "Thousands sold",
  ])
    assert.ok(xml.includes(fragment), fragment);
  const result = await importPptx(pptx);
  const axes = chartAt(result.document, 0).props.axes!;
  assert.ok(axes.category?.kind === "category" && axes.value?.kind === "value");
  assert.deepEqual(
    [
      axes.category.tickLabelSkip,
      axes.category.tickMarkSkip,
      axes.category.labelOffset,
    ],
    [2, 3, 125],
  );
  assert.deepEqual(
    { ...(axes.value.displayUnits as object) },
    { unit: "thousands", title: "Thousands sold" },
  );
  assert.equal(axes.value.crossBetween, "midCategory");
});

it("imports chart paragraph spacing with local diagnostics for malformed attributes", async () => {
  const pptx = await buildChartDeck({
    title: "Revenue",
    style: { width: 600, height: 320, spacingAfter: 4 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A"] },
        series: [{ name: "Sales", values: [7], dataLabels: { value: true } }],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const source = strFromU8(parts[part]!);
  const root = "/c:chartSpace/c:chart";
  const titlePath = root + "/c:title/c:tx/c:rich/a:p/a:pPr";
  const labelPath =
    root + "/c:plotArea/c:pieChart/c:ser/c:dLbls/c:txPr/a:p/a:pPr";
  for (const [points, percent, after, titleLine, labelLine, spacing] of [
    ["1", "1", "0", "0.01pt", "0.001%", 0],
    ["158400", "13200000", "158400", "1584pt", "13200%", 2112],
    ["0", "0", "-1", undefined, undefined, undefined],
    ["158401", "13200001", "150", undefined, undefined, 2],
    ["1500", "120000", "158401", "15pt", "120%", undefined],
    ["1.5", "1.5", "1.5", undefined, undefined, undefined],
  ] as const) {
    const afterXml = `<a:spcAft><a:spcPts val="${after}"/></a:spcAft>`;
    const color =
      '<a:defRPr><a:solidFill><a:srgbClr val="336699"/></a:solidFill></a:defRPr>';
    const title = `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPts val="${points}"/></a:lnSpc>${afterXml}${color}</a:pPr><a:r><a:t>Revenue</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
    const label = `<c:dLbls><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="r"><a:lnSpc><a:spcPct val="${percent}"/></a:lnSpc>${afterXml}${color}</a:pPr></a:p></c:txPr><c:showVal val="1"/></c:dLbls>`;
    const xml = source
      .replace(/<c:title>.*?<\/c:title>/su, title)
      .replace(/<c:dLbls>.*?<\/c:dLbls>/su, label);
    const imported = await importPptx(
      zipSync({ ...parts, [part]: strToU8(xml) }),
    );
    const diagnostics = imported.report.diagnostics.map((issue) => {
      assert.equal(issue.code, "invalid-xml-value");
      assert.equal(issue.disposition, "omitted");
      assert.equal(issue.location.part, part);
      assert.equal(issue.attributeOrElement, "@val");
      return [issue.location.xpath, issue.rawValue];
    });
    const expected = [
      ...(titleLine === undefined
        ? [[titlePath + "/a:lnSpc/a:spcPts/@val", points]]
        : []),
      ...(labelLine === undefined
        ? [[labelPath + "/a:lnSpc/a:spcPct/@val", percent]]
        : []),
      ...(spacing === undefined
        ? [
            [titlePath + "/a:spcAft/a:spcPts/@val", after],
            [labelPath + "/a:spcAft/a:spcPts/@val", after],
          ]
        : []),
    ];
    assert.deepEqual(new Set(diagnostics), new Set(expected));
    const { node, props } = chartAt(imported.document, 0);
    assert.ok(typeof props.title === "object");
    assert.equal(props.title.text, "Revenue");
    assert.equal(props.title.style?.align, "center");
    assert.equal(props.title.style?.color, "#336699");
    assert.equal(props.title.style?.lineHeight, titleLine);
    assert.equal(props.title.style?.spacingAfter, spacing);
    const labels = seriesOf(props.groups[0])[0]?.dataLabels;
    assert.ok(labels);
    assert.equal(labels.value, true);
    assert.equal(labels.style?.align, "right");
    assert.equal(labels.style?.color, "#336699");
    assert.equal(labels.style?.lineHeight, labelLine);
    assert.equal(labels.style?.spacingAfter, spacing);
    if (points === "158401") {
      node.style({ fontFamily: jostFont });
      const resolved = await resolveDocument(imported.document);
      const preview = await paint(resolved);
      assert.deepEqual(preview.pages[0]?.errors, []);
      assert.match(preview.pages[0]?.svg ?? "", /<path [^>]+fill="#336699"/iu);
      const rebuilt = await emit(resolved);
      assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
      const roundtrip = await importPptx(rebuilt.pptx);
      assert.deepEqual(roundtrip.report.diagnostics, []);
      const chart = chartAt(roundtrip.document, 0).props;
      assert.deepEqual(chart.title, props.title);
      assert.deepEqual(seriesOf(chart.groups[0])[0]?.dataLabels, labels);
    }
  }
});

describe("chart import, editing, and native-23-absent roundtrip", () => {
  it("imports, detaches, edits shared duplicate categories & secondary axes, and paints with regenerated workbook", async () => {
    const initialPptx = await buildChartDeck({
      id: "combo",
      title: "Combo Overview",
      legend: "bottom",
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 600,
        height: 320,
        fontFamily: jostFont,
        fontSize: 11,
      },
      axes: {
        period: { kind: "category", title: "Period" },
        amount: { kind: "value", position: "left", min: 0, max: 50 },
        share: {
          kind: "value",
          position: "right",
          min: 0,
          max: 1,
          numberFormat: "0%",
        },
      },
      groups: [
        {
          kind: "column",
          axes: { category: "period", value: "amount" },
          data: {
            kind: "shared-categories",
            categories: ["Q1", "Q1", "Q3"],
          },
          series: [{ name: "Actual", values: [12, null, 28] }],
        },
        {
          kind: "line",
          axes: { category: "period", value: "share" },
          data: {
            kind: "shared-categories",
            categories: ["Q1", "Q1", "Q3"],
          },
          series: [{ name: "Rate", values: [0.25, 0.5, 0.75] }],
        },
      ],
    });

    const inputCopy = new Uint8Array(initialPptx);
    const pendingImported = importPptx(inputCopy);
    inputCopy.fill(0);
    const imported = await pendingImported;

    assert.deepEqual(imported.report.diagnostics, []);
    const { node: chartNode, props } = chartAt(imported.document, 0);
    assert.equal(chartNode.kind, "chart");
    assert.equal(props.groups.length, 2);

    const editedCategories = ["H1", "H1", "H2"] as const;
    const [colGroup, lineGroup] = props.groups;
    assert.ok(colGroup?.kind === "column");
    assert.ok(lineGroup?.kind === "line");
    const colAxes = colGroup.axes!;
    const lineAxes = lineGroup.axes!;
    assert.ok("category" in colAxes && "value" in colAxes);
    assert.ok("category" in lineAxes && "value" in lineAxes);

    const nextAxes: Record<string, NonNullable<ChartProps["axes"]>[string]> = {
      ...props.axes,
    };
    const secondaryValAxis = nextAxes[lineAxes.value];
    assert.ok(secondaryValAxis?.kind === "value");
    nextAxes[lineAxes.value] = { ...secondaryValAxis, max: 2 };

    chartNode
      .set({
        axes: nextAxes,
        groups: [
          {
            ...colGroup,
            data: { kind: "shared-categories", categories: editedCategories },
            series: [{ name: "Actual", values: [18, 0, 35] }],
          },
          {
            ...lineGroup,
            data: { kind: "shared-categories", categories: editedCategories },
            series: [{ name: "Rate", values: [0.4, null, 1.2] }],
          },
        ],
      })
      .style({ fontFamily: jostFont, fontSize: 11 });

    const resolution = await resolveDocument(imported.document);
    const { pptx } = await emit(resolution);
    const painted = await paint(resolution);
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.ok(painted.pages[0]?.png instanceof Uint8Array);

    const validation = await validatePptx(pptx);
    assert.deepEqual(validation.errors, []);
    const fileChart = validation.slides[0]?.objects[0]?.chart;
    assert.ok(fileChart);
    assert.deepEqual(fileChart.types, ["barChart", "lineChart"]);
    assert.deepEqual(
      fileChart.series.map(({ name, groupIndex, categories, values }) => ({
        name,
        groupIndex,
        categories,
        values,
      })),
      [
        {
          name: "Actual",
          groupIndex: 0,
          categories: ["H1", "H1", "H2"],
          values: [18, 0, 35],
        },
        {
          name: "Rate",
          groupIndex: 1,
          categories: ["H1", "H1", "H2"],
          values: [0.4, null, 1.2],
        },
      ],
    );
    assert.equal(fileChart.axes[2]?.max, 2);
    assert.deepEqual(fileChart.embeddedWorkbook?.series, fileChart.series);
  });

  it("imports, edits independent doughnut ring categories (c15:datalabelsRange), and paints cleanly", async () => {
    const initialPptx = await buildChartDeck({
      id: "rings",
      legend: "right",
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 600,
        height: 320,
        fontFamily: jostFont,
        fontSize: 11,
      },
      groups: [
        {
          kind: "doughnut",
          data: { kind: "independent-categories" },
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
    });

    const inputCopy = new Uint8Array(initialPptx);
    const pendingImported = importPptx(inputCopy);
    inputCopy.fill(0);
    const imported = await pendingImported;
    assert.deepEqual(imported.report.diagnostics, []);

    const { node: chartNode, props } = chartAt(imported.document, 0);
    const rawGroup = props.groups[0]!;
    assert.ok(
      rawGroup.kind === "doughnut" &&
        rawGroup.data.kind === "independent-categories",
    );
    const group = rawGroup as Extract<
      DoughnutChartGroup,
      { readonly data: IndependentCategoryData }
    >;
    chartNode
      .set({
        groups: [
          {
            ...group,
            series: [
              {
                ...group.series[0]!,
                categories: ["Direct", "Referral", "Referral"],
                values: [50, 25, 25],
              },
              group.series[1]!,
            ],
          },
        ],
      })
      .style({ fontFamily: jostFont, fontSize: 11 });

    const resolution = await resolveDocument(imported.document);
    const { pptx } = await emit(resolution);
    const painted = await paint(resolution);
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.ok(painted.pages[0]?.png instanceof Uint8Array);

    const validation = await validatePptx(pptx);
    assert.deepEqual(validation.errors, []);
    const fileChart = validation.slides[0]?.objects[0]?.chart;
    assert.ok(fileChart);
    assert.deepEqual(fileChart.extensions, ["c15"]);
    assert.deepEqual(fileChart.series[0]?.categories, [
      "Direct",
      "Referral",
      "Referral",
    ]);
    assert.deepEqual(fileChart.series[0]?.values, [50, 25, 25]);
    assert.deepEqual(fileChart.series[0]?.datalabelsRange?.categories, [
      "Direct",
      "Referral",
      "Referral",
    ]);
    assert.equal(fileChart.series[0]?.showDataLabelsRange, true);
    assert.deepEqual(fileChart.series[1]?.categories, ["Partner", "Direct"]);
    assert.deepEqual(
      fileChart.embeddedWorkbook?.series,
      fileChart.series.map(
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
  });

  it("imports all 6 native-23-absent PowerPoint & WPS fixtures, distinguishes [] vs null vs 0, and fills empty series after input zeroing", async () => {
    const emptyFiles = [
      "23-absent-pp-untouched.pptx",
      "23-absent-pp-filled-cells.pptx",
      "23-absent-wps-untouched.pptx",
      "23-absent-wps-filled-cells.pptx",
    ] as const;

    function checkEmptyReferences(
      file: string,
      diagnostics: Awaited<
        ReturnType<typeof importPptx>
      >["report"]["diagnostics"],
    ) {
      // PowerPoint preserves six cache-less multi-level references for these empty series.
      const chartAndSlideDiagnostics = diagnostics.filter(
        (d) =>
          d.location.part.startsWith("ppt/charts/") ||
          /^ppt\/slides\/slide\d+\.xml$/u.test(d.location.part),
      );
      const references = file.includes("-pp-")
        ? [
            ["chart4", "barChart[1]/c:ser[1]"],
            ["chart4", "barChart[1]/c:ser[2]"],
            ["chart4", "barChart[2]/c:ser"],
            ["chart6", "doughnutChart/c:ser"],
            ["chart10", "lineChart/c:ser[1]"],
            ["chart10", "lineChart/c:ser[2]"],
          ]
        : [];
      assert.deepEqual(
        chartAndSlideDiagnostics.map((d) => [
          d.code,
          d.disposition,
          d.location.part,
          d.location.xpath,
        ]),
        references.map(([part, path]) => [
          "unsupported-mechanism",
          "omitted",
          `ppt/charts/${part}.xml`,
          `/c:chartSpace/c:chart/c:plotArea/c:${path}/c:cat/c:multiLvlStrRef`,
        ]),
        file,
      );
    }
    for (const file of emptyFiles) {
      const bytes = new Uint8Array(
        readFileSync(
          new URL(`./fixtures/native-23-absent/${file}`, import.meta.url),
        ),
      );
      const pendingImported = importPptx(bytes);
      bytes.fill(0);
      const imported = await pendingImported;

      checkEmptyReferences(file, imported.report.diagnostics);
      assert.equal(imported.report.slideCount, 10);

      // Slide 1: empty column ([] vs [])
      const colEmpty = chartAt(imported.document, 0).props.groups[0]!;
      assert.equal(colEmpty.kind, "column");
      if (colEmpty.kind === "column") {
        assert.ok(colEmpty.data.kind === "shared-categories");
        assert.deepEqual(colEmpty.data.categories, []);
        assert.deepEqual(colEmpty.series[0]?.values, []);
      }

      // Slide 2: missing values column (["Q1","Q2","Q3"] vs [null, null, null])
      const colMissing = chartAt(imported.document, 1).props.groups[0]!;
      if (colMissing.kind === "column") {
        assert.ok(colMissing.data.kind === "shared-categories");
        assert.deepEqual(colMissing.data.categories, ["Q1", "Q2", "Q3"]);
        assert.deepEqual(colMissing.series[0]?.values, [null, null, null]);
      }

      // Slide 3: zero values column (["Q1","Q2","Q3"] vs [0, 0, 0])
      const colZero = chartAt(imported.document, 2).props.groups[0]!;
      if (colZero.kind === "column") {
        assert.ok(colZero.data.kind === "shared-categories");
        assert.deepEqual(colZero.data.categories, ["Q1", "Q2", "Q3"]);
        assert.deepEqual(colZero.series[0]?.values, [0, 0, 0]);
      }

      // Slide 4: empty multi-group column
      const colMulti = chartAt(imported.document, 3).props.groups;
      assert.equal(colMulti.length, 2);
      assert.equal(seriesOf(colMulti[0]).length, 2);
      assert.equal(seriesOf(colMulti[1]).length, 1);

      // Slide 5: pie empty
      const pieEmpty = chartAt(imported.document, 4).props.groups[0]!;
      assert.equal(pieEmpty.kind, "pie");
      if (pieEmpty.kind === "pie") {
        assert.deepEqual(pieEmpty.data.categories, []);
        assert.deepEqual(pieEmpty.series[0]?.values, []);
      }

      // Slide 6: doughnut empty
      const doughnutEmpty = chartAt(imported.document, 5).props.groups[0]!;
      assert.equal(doughnutEmpty.kind, "doughnut");

      // Slide 7: scatter empty ([] vs [])
      const scatterEmpty = chartAt(imported.document, 6).props.groups[0]!;
      assert.equal(scatterEmpty.kind, "scatter");
      if (scatterEmpty.kind === "scatter") {
        assert.deepEqual(scatterEmpty.series[0]?.x, []);
        assert.deepEqual(scatterEmpty.series[0]?.y, []);
      }

      // Slide 8: scatter missing ([null, null, null])
      const scatterMissing = chartAt(imported.document, 7).props.groups[0]!;
      if (scatterMissing.kind === "scatter") {
        assert.deepEqual(scatterMissing.series[0]?.x, [null, null, null]);
        assert.deepEqual(scatterMissing.series[0]?.y, [null, null, null]);
      }

      // Slide 9: scatter zero ([0, 0, 0])
      const scatterZero = chartAt(imported.document, 8).props.groups[0]!;
      if (scatterZero.kind === "scatter") {
        assert.deepEqual(scatterZero.series[0]?.x, [0, 0, 0]);
        assert.deepEqual(scatterZero.series[0]?.y, [0, 0, 0]);
      }

      // Slide 10: empty multi-series line chart
      const lineMulti = chartAt(imported.document, 9).props.groups;
      assert.equal(lineMulti.length, 1);
      assert.equal(lineMulti[0]?.kind, "line");
      assert.equal(lineMulti[0]?.series.length, 2);
    }

    // Rebound range fixtures (PP & WPS)
    for (const file of [
      "23-absent-pp-filled-range.pptx",
      "23-absent-wps-series-ui.pptx",
    ] as const) {
      const bytes = new Uint8Array(
        readFileSync(
          new URL(`./fixtures/native-23-absent/${file}`, import.meta.url),
        ),
      );
      const pendingImported = importPptx(bytes);
      bytes.fill(0);
      const imported = await pendingImported;
      checkEmptyReferences(file, imported.report.diagnostics);

      const s1Col = chartAt(imported.document, 0).props.groups[0]!;
      assert.equal(s1Col.kind, "column");
      if (s1Col.kind === "column") {
        assert.ok(s1Col.data.kind === "shared-categories");
        assert.deepEqual(s1Col.data.categories, ["A", "B"]);
        assert.deepEqual(s1Col.series[0]?.values, [3, 7]);
      }

      if (file === "23-absent-pp-filled-range.pptx") {
        const s5Pie = chartAt(imported.document, 4).props.groups[0]!;
        if (s5Pie.kind === "pie") {
          assert.deepEqual(s5Pie.data.categories, ["One", "Two"]);
          assert.deepEqual(s5Pie.series[0]?.values, [2, 5]);
        }
        const s7Scatter = chartAt(imported.document, 6).props.groups[0]!;
        if (s7Scatter.kind === "scatter") {
          assert.deepEqual(s7Scatter.series[0]?.x, [2, 5]);
          assert.deepEqual(s7Scatter.series[0]?.y, [4, 1]);
        }
      }
    }

    // Fill empty series from both untouched PP and WPS fixtures after input zeroing
    for (const untouched of [
      "23-absent-pp-untouched.pptx",
      "23-absent-wps-untouched.pptx",
    ] as const) {
      const bytes = new Uint8Array(
        readFileSync(
          new URL(`./fixtures/native-23-absent/${untouched}`, import.meta.url),
        ),
      );
      const pendingImported = importPptx(bytes);
      bytes.fill(0);
      const imported = await pendingImported;

      // Attach a monochrome TTF theme font so all 10 slides paint cleanly with zero diagnostics.
      const fontFallbackTheme = defineTheme({
        fonts: { major: jostFont, minor: jostFont },
      });
      imported.document.set({ theme: fontFallbackTheme });
      if (imported.document instanceof DeckContainer) {
        for (const master of imported.document.masters) {
          if (isTheme(master.theme)) {
            master.theme.set({ fonts: { major: jostFont, minor: jostFont } });
          }
        }
      }

      const bindChartFont = (props: ChartProps) => {
        const mapStyle = (style: ChartProps["style"] | undefined) =>
          style === undefined ? undefined : { ...style, fontFamily: jostFont };
        const mapTitle = (title: ChartProps["title"]) => {
          if (title === undefined || typeof title === "string") return title;
          const nextStyle = mapStyle(title.style);
          return nextStyle === undefined
            ? { text: title.text }
            : { ...title, style: nextStyle };
        };
        const mapAxes = (axes: ChartProps["axes"]) => {
          if (axes === undefined) return undefined;
          const entries = Object.entries(axes).map(([key, ax]) => {
            const nextStyle = mapStyle(ax.style);
            const nextTitle = mapTitle(ax.title);
            return [
              key,
              {
                ...ax,
                ...(nextStyle === undefined ? {} : { style: nextStyle }),
                ...(nextTitle === undefined ? {} : { title: nextTitle }),
              },
            ];
          });
          return Object.fromEntries(entries) as NonNullable<ChartProps["axes"]>;
        };
        const nextTitle = mapTitle(props.title);
        const nextAxes = mapAxes(props.axes);
        return {
          ...(nextTitle === undefined ? {} : { title: nextTitle }),
          ...(nextAxes === undefined ? {} : { axes: nextAxes }),
        };
      };

      const { node: colChart, props: colProps } = chartAt(imported.document, 0);
      const colGroup = colProps.groups[0]!;
      assert.ok(colGroup.kind === "column");
      assert.equal(colGroup.stacking, undefined);
      colChart
        .set({
          ...bindChartFont(colProps),
          groups: [
            {
              ...colGroup,
              data: {
                kind: "shared-categories",
                categories: ["Jan", "Jan", "Mar"],
              },
              series: [{ ...colGroup.series[0]!, values: [10, null, 25] }],
            },
          ],
        })
        .style({ ...colProps.style, fontFamily: jostFont });

      const { node: pieChart, props: pieProps } = chartAt(imported.document, 4);
      const pieGroup = pieProps.groups[0]!;
      assert.ok(pieGroup.kind === "pie");
      pieChart
        .set({
          ...bindChartFont(pieProps),
          groups: [
            {
              ...pieGroup,
              data: { kind: "shared-categories", categories: ["A", "B"] },
              series: [{ ...pieGroup.series[0]!, values: [60, 40] }],
            },
          ],
        })
        .style({ ...pieProps.style, fontFamily: jostFont });

      const { node: scatterChart, props: scatterProps } = chartAt(
        imported.document,
        6,
      );
      const scatterGroup = scatterProps.groups[0]!;
      assert.ok(scatterGroup.kind === "scatter");
      assert.ok(
        scatterGroup.line === "straight" && scatterGroup.markers !== false,
      );
      scatterChart
        .set({
          ...bindChartFont(scatterProps),
          groups: [
            {
              ...scatterGroup,
              series: [
                {
                  ...scatterGroup.series[0]!,
                  x: [1, null, 3],
                  y: [2, 4, null],
                },
              ],
            },
          ],
        })
        .style({ ...scatterProps.style, fontFamily: jostFont });

      const resolution = await resolveDocument(imported.document);
      const { pptx } = await emit(resolution);
      const painted = await paint(resolution, { pages: [1, 5, 7] });
      for (const page of painted.pages) {
        assert.deepEqual(page.errors, [], `${untouched} page ${page.page}`);
        assert.ok(page.png instanceof Uint8Array);
      }

      const validation = await validatePptx(pptx);
      assert.deepEqual(validation.errors, [], untouched);
      const s1Chart = validation.slides[0]?.objects[0]?.chart;
      assert.deepEqual(s1Chart?.series[0]?.categories, ["Jan", "Jan", "Mar"]);
      assert.deepEqual(s1Chart?.series[0]?.values, [10, null, 25]);
      assert.deepEqual(s1Chart?.embeddedWorkbook?.series, s1Chart?.series);

      const s7Chart = validation.slides[6]?.objects[0]?.chart;
      assert.deepEqual(s7Chart?.series[0]?.x, [1, null, 3]);
      assert.deepEqual(s7Chart?.series[0]?.y, [2, 4, null]);
      assert.deepEqual(s7Chart?.embeddedWorkbook?.series, s7Chart?.series);
    }
  });

  it("omits a date group with no valid calendar observations", async () => {
    const pptx = await buildChartDeck({
      style: {
        position: "absolute",
        left: 10,
        top: 10,
        width: 400,
        height: 240,
      },
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A"] },
          series: [{ name: "S", values: [5] }],
        },
      ],
    });
    const parts = unzipSync(pptx);
    const part = "ppt/charts/chart1.xml";
    parts[part] = strToU8(
      strFromU8(parts[part]!).replaceAll("c:catAx", "c:dateAx"),
    );
    const { document, report } = await importPptx(zipSync(parts));
    const diagnostics = report.diagnostics.filter(
      (d) => d.location.part === part,
    );
    assert.deepEqual(
      diagnostics.map((d) => [
        d.code,
        d.category,
        d.disposition,
        d.location.xpath,
        "localName" in d ? d.localName : undefined,
      ]),
      [
        [
          "corrupt-part",
          "corrupt-input",
          "omitted",
          "/c:chartSpace/c:chart/c:plotArea/c:barChart",
          undefined,
        ],
      ],
    );
    assert.ok(
      !slideAt(document, 0).children.some(
        (node) => "kind" in node && node.kind === "chart",
      ),
    );
  });

  it.each(["serAx"])(
    "keeps an independent chart group when another references %s",
    async (axisTag) => {
      const pptx = await buildChartDeck({
        style: {
          position: "absolute",
          left: 10,
          top: 10,
          width: 400,
          height: 240,
        },
        axes: {
          period: { kind: "category" },
          amount: { kind: "value" },
          section: { kind: "category", position: "top" },
          count: { kind: "value", position: "right" },
        },
        groups: [
          {
            kind: "column",
            axes: { category: "period", value: "amount" },
            data: { kind: "shared-categories", categories: ["A"] },
            series: [{ name: "Amount", values: [5] }],
          },
          {
            kind: "line",
            axes: { category: "section", value: "count" },
            data: { kind: "shared-categories", categories: ["B"] },
            series: [{ name: "Count", values: [8] }],
          },
        ],
      });
      const parts = unzipSync(pptx);
      const part = "ppt/charts/chart1.xml";
      const originalXml = strFromU8(parts[part]!);
      const plotPath = "/c:chartSpace/c:chart/c:plotArea";
      const unsupportedAxis = originalXml.replace(
        /<c:catAx>[^]*?<\/c:catAx>/u,
        (axis) => axis.replaceAll("c:catAx", `c:${axisTag}`),
      );
      const damageIndependentReference = (xml: string) =>
        xml.replace(/<c:barChart>[^]*?<\/c:barChart>/u, (group) =>
          group.replace(
            /<c:axId val="\d+"\/><\/c:barChart>$/u,
            '<c:axId val="999"/></c:barChart>',
          ),
        );
      const removeAxisDefinition = originalXml.replace(
        /<c:catAx>[^]*?<\/c:catAx>/u,
        "",
      );
      const removeAxisReference = unsupportedAxis.replace(
        /<c:axId val="\d+"\/><\/c:barChart>/u,
        "</c:barChart>",
      );
      const unsupported = [
        "unsupported-mechanism",
        "unsupported",
        "omitted",
        `${plotPath}/c:${axisTag}`,
        axisTag,
      ];
      const corrupt = [
        "corrupt-part",
        "corrupt-input",
        "omitted",
        `${plotPath}/c:barChart`,
        undefined,
      ];

      for (const [xml, expected] of [
        [unsupportedAxis, [unsupported]],
        [damageIndependentReference(unsupportedAxis), [unsupported, corrupt]],
        [removeAxisReference, [unsupported, corrupt]],
        [removeAxisDefinition, [corrupt]],
      ] as const) {
        parts[part] = strToU8(xml);
        const { document, report } = await importPptx(zipSync(parts));
        const diagnostics = report.diagnostics.filter(
          (d) => d.location.part === part,
        );
        assert.deepEqual(
          diagnostics.map((d) => [
            d.code,
            d.category,
            d.disposition,
            d.location.xpath,
            "localName" in d ? d.localName : undefined,
          ]),
          expected,
        );
        const { node, props } = chartAt(document, 0);
        assert.equal(props.groups.length, 1);
        const group = props.groups[0];
        assert.ok(group?.kind === "line" && group.axes !== undefined);
        assert.equal(props.axes?.[group.axes.category]?.kind, "category");
        assert.equal(props.axes?.[group.axes.value]?.kind, "value");
        assert.deepEqual(
          { ...group.data },
          { kind: "shared-categories", categories: ["B"] },
        );
        assert.deepEqual(
          group.series.map(({ name, values }) => ({ name, values })),
          [{ name: "Count", values: [8] }],
        );
        node.set({
          groups: [{ ...group, series: [{ name: "Count", values: [14] }] }],
        });
        const rebuilt = await emit(await resolveDocument(document));
        const validation = await validatePptx(rebuilt.pptx);
        assert.deepEqual(validation.errors, []);
        const rebuiltChart = validation.slides[0]?.objects[0]?.chart;
        assert.deepEqual(rebuiltChart?.types, ["lineChart"]);
        assert.deepEqual(rebuiltChart?.series[0]?.values, [14]);
      }
    },
  );

  it.each(["bar3DChart", "pie3DChart", "surfaceChart", "surface3DChart"])(
    "reports only the unsupported mechanism when the only chart group is %s",
    async (groupTag) => {
      const pptx = await buildChartDeck({
        style: {
          position: "absolute",
          left: 10,
          top: 10,
          width: 400,
          height: 240,
        },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["A"] },
            series: [{ name: "S", values: [5] }],
          },
        ],
      });
      const parts = unzipSync(pptx);
      const part = "ppt/charts/chart1.xml";
      const xml = strFromU8(parts[part]!);
      parts[part] = strToU8(xml.replaceAll("c:barChart", `c:${groupTag}`));

      const { document, report } = await importPptx(zipSync(parts));
      const diagnostics = report.diagnostics.filter(
        (d) => d.location.part === part,
      );
      assert.deepEqual(
        diagnostics.map((d) => [
          d.code,
          d.category,
          d.disposition,
          d.location.xpath,
          "localName" in d ? d.localName : undefined,
        ]),
        [
          [
            "unsupported-mechanism",
            "unsupported",
            "omitted",
            `/c:chartSpace/c:chart/c:plotArea/c:${groupTag}`,
            groupTag,
          ],
        ],
      );
      assert.ok(
        !slideAt(document, 0).children.some(
          (node) => "kind" in node && node.kind === "chart",
        ),
      );
    },
  );

  it("isolates missing/corrupt chart relationships and malformed chart XML while keeping sibling content", async () => {
    const basePptx = await buildChartDeck({
      id: "healthy",
      style: {
        position: "absolute",
        left: 10,
        top: 10,
        width: 400,
        height: 240,
      },
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A"] },
          series: [{ name: "S", values: [5] }],
        },
      ],
    });
    const parts = unzipSync(basePptx);

    // 1. Corrupt chart XML
    const corruptXml = zipSync({
      ...parts,
      "ppt/charts/chart1.xml": strToU8("<c:chartSpace><broken"),
    });
    const corruptResult = await importPptx(corruptXml);
    assert.ok(
      corruptResult.report.diagnostics.some(
        (d) =>
          d.code === "corrupt-part" &&
          d.location.part === "ppt/charts/chart1.xml",
      ),
    );
    assert.equal(
      slideAt(corruptResult.document, 0).children.filter(
        (c) => "kind" in c && c.kind === "chart",
      ).length,
      0,
    );

    // 2. Missing chart target part
    const { "ppt/charts/chart1.xml": _removed, ...withoutChart } = parts;
    const missingPart = zipSync(withoutChart);
    const missingResult = await importPptx(missingPart);
    assert.ok(
      missingResult.report.diagnostics.some(
        (d) =>
          d.code === "missing-target-part" &&
          d.targetPart === "ppt/charts/chart1.xml",
      ),
    );

    // 3. Broken chart relationship on slide
    const slideRels = strFromU8(
      parts["ppt/slides/_rels/slide1.xml.rels"]!,
    ).replace(/Id="rId\d+"(?=[^>]*chart1\.xml)/u, 'Id="rId99"');
    const brokenRel = zipSync({
      ...parts,
      "ppt/slides/_rels/slide1.xml.rels": strToU8(slideRels),
    });
    const brokenResult = await importPptx(brokenRel);
    assert.ok(
      brokenResult.report.diagnostics.some(
        (d) => d.code === "broken-relationship" && d.location.slideIndex === 0,
      ),
    );
  });

  it("enforces cross-group shared category domain and axis topology invariants in domain operations", async () => {
    await assert.rejects(
      async () =>
        resolveDocument(
          deck({ width: 640, height: 360 }).append(
            slide({ id: "mismatch" }).append(
              chart({
                id: "mismatch-chart",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 400,
                  height: 240,
                },
                axes: {
                  cat: { kind: "category" },
                  val: { kind: "value" },
                },
                groups: [
                  {
                    kind: "column",
                    axes: { category: "cat", value: "val" },
                    data: {
                      kind: "shared-categories",
                      categories: ["A", "B"],
                    },
                    series: [{ name: "S1", values: [1, 2] }],
                  },
                  {
                    kind: "line",
                    axes: { category: "cat", value: "val" },
                    data: {
                      kind: "shared-categories",
                      categories: ["A", "C"],
                    },
                    series: [{ name: "S2", values: [3, 4] }],
                  },
                ],
              }),
            ),
          ),
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(({ code }) => code === "invalid-prop"),
    );
  });

  it("roundtrips chart presentation, 3-level labels, point overrides, trendlines, error bars, and axis crossings without leakage", async () => {
    const initialDoc = deck({
      width: 640,
      height: 360,
      theme: defineTheme({
        colors: { accent1: "#2563EB", accent2: "#F59E0B", dk1: "#0F172A" },
        fonts: { major: jostFont, minor: jostFont },
      }),
    }).append(
      slide({ id: "presentation-cartesian" }).append(
        chart({
          id: "col-line-rich",
          title: {
            text: "Rich Presentation",
            style: { fontSize: 16, fontWeight: "bold", color: "#1D4ED8" },
          },
          legend: "topRight",
          displayBlanksAs: "gap",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 600,
            height: 320,
            fontFamily: jostFont,
            fontSize: 11,
            color: "#0F172A",
          },
          axes: {
            cat: {
              kind: "category",
              position: "top",
              reversed: true,
              majorTickMark: "out",
              tickLabelPosition: "high",
              title: { text: "Period", style: { color: "#334155" } },
              line: { color: "#475569", width: 1.5, dash: "dashDot" },
            },
            val: {
              kind: "value",
              position: "left",
              reversed: true,
              min: 0,
              max: 100,
              majorUnit: 25,
              minorUnit: 5,
              numberFormat: "$#,##0",
              crosses: "min",
              gridlines: { color: "#CBD5E1", width: 1, dash: "dash" },
              minorGridlines: true,
              style: { fontSize: 10, color: "#334155" },
              title: "Amount",
            },
            cat2: {
              kind: "category",
              visible: false,
            },
            val2: {
              kind: "value",
              position: "right",
              min: 0,
              max: 50,
              crossesAt: 2,
              numberFormat: "0.0",
            },
          },
          groups: [
            {
              kind: "column",
              axes: { category: "cat", value: "val" },
              gapWidth: 80,
              overlap: -15,
              data: {
                kind: "shared-categories",
                categories: ["Q1", "Q2", "Q3", "Q4"],
              },
              dataLabels: {
                value: true,
                position: "outsideEnd",
                numberFormat: "#,##0",
                style: {
                  color: "#0F172A",
                  textDecoration: "underline",
                  textTransform: "uppercase",
                },
              },
              series: [
                {
                  name: "Primary",
                  color: "#2563EB",
                  values: [20, 45, 65, 80],
                  dataLabels: { style: { fontSize: "14pt", letterSpacing: 1 } },
                  points: {
                    1: {
                      color: "#DC2626",
                      dataLabels: {
                        position: "insideEnd",
                        style: {
                          color: "#FFFFFF",
                          fontWeight: "bold",
                          textTransform: "none",
                          textDecoration: "none",
                          letterSpacing: 0,
                          lang: "fr-FR",
                        },
                      },
                    },
                    3: { dataLabels: false },
                  },
                  trendlines: [
                    {
                      type: "polynomial",
                      order: 2,
                      intercept: 5,
                      forward: 1,
                      backward: 0.5,
                      displayEquation: true,
                      displayRSquared: true,
                      line: { color: "#EF4444", width: 2, dash: "dash" },
                    },
                  ],
                  errorBars: {
                    type: "fixed",
                    value: 4,
                    include: "plus",
                    endCap: false,
                    line: { color: "#111827", width: 1.5 },
                  },
                },
                {
                  name: "Muted",
                  color: "#94A3B8",
                  values: [15, 30, 40, 50],
                  dataLabels: false,
                },
              ],
            },
            {
              kind: "line",
              axes: { category: "cat2", value: "val2" },
              data: {
                kind: "shared-categories",
                categories: ["Q1", "Q2", "Q3", "Q4"],
              },
              series: [
                {
                  name: "Signal",
                  color: "#10B981",
                  line: { width: 2, dash: "longDash" },
                  smooth: true,
                  marker: {
                    symbol: "diamond",
                    size: 7,
                    fill: "#10B981",
                    line: { color: "#064E3B", width: 1 },
                  },
                  values: [10, 20, 30, 40],
                  points: {
                    2: {
                      marker: { symbol: "star", size: 10, fill: "#F59E0B" },
                    },
                  },
                },
              ],
            },
          ],
        }),
      ),
      slide({ id: "presentation-scatter-pie" }).append(
        chart({
          id: "scatter-rich",
          plotArea: { layout: { left: 48, top: 36, width: 220, height: 220 } },
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 300,
            height: 300,
            fontFamily: jostFont,
            fontSize: 10,
          },
          axes: {
            x: { kind: "value", min: 0, max: 10, crossesAt: 5 },
            y: { kind: "value", min: -10, max: 10, crosses: "autoZero" },
          },
          groups: [
            {
              kind: "scatter",
              axes: { x: "x", y: "y" },
              data: { kind: "xy" },
              line: "straight",
              markers: true,
              series: [
                {
                  name: "XY",
                  color: "#6366F1",
                  x: [1, 2, 4, 8],
                  y: [2, 4, 6, 9],
                  trendlines: [
                    { type: "exponential", line: { color: "#EC4899" } },
                    { type: "logarithmic" },
                    { type: "power" },
                    { type: "movingAverage", period: 2 },
                  ],
                  errorBars: {
                    x: {
                      type: "custom",
                      include: "both",
                      plus: [0.5, 0.5, 0.5, 0.5],
                      minus: [0.2, 0.2, 0.2, 0.2],
                    },
                    y: { type: "standardError", include: "both" },
                  },
                },
              ],
            },
          ],
        }),
        chart({
          id: "pie-rich",
          style: {
            position: "absolute",
            left: 324,
            top: 16,
            width: 300,
            height: 300,
            fontFamily: jostFont,
            fontSize: 10,
          },
          groups: [
            {
              kind: "pie",
              firstSliceAngle: 45,
              explosion: 12,
              data: {
                kind: "shared-categories",
                categories: ["Alpha", "Beta", "Gamma"],
              },
              dataLabels: {
                value: true,
                percent: true,
                separator: " | ",
                position: "outsideEnd",
                leaderLines: { color: "#1E293B", width: 1.5, dash: "dot" },
              },
              series: [
                {
                  name: "Share",
                  values: [50, 30, 20],
                  points: {
                    0: {
                      color: "#2563EB",
                      explosion: 18,
                      dataLabels: { style: { color: "#1E3A8A" } },
                    },
                  },
                },
              ],
            },
          ],
        }),
      ),
    );

    const initialEmit = await emit(await resolveDocument(initialDoc), {
      embedFonts: "subset",
    });
    const inputCopy = new Uint8Array(initialEmit.pptx);
    const pendingImported = importPptx(inputCopy);
    inputCopy.fill(0);
    const imported = await pendingImported;

    assert.deepEqual(imported.report.diagnostics, []);

    // Chart 1 (cartesian combo): verify presentation options, labels, trendlines, error bars, and crossing survived import
    const { node: colLineNode, props: colLineProps } = chartAt(
      imported.document,
      0,
    );
    assert.equal(colLineProps.legend, "topRight");
    assert.equal(colLineProps.plotArea, undefined);
    assert.ok(typeof colLineProps.title === "object");
    assert.equal(colLineProps.title.text, "Rich Presentation");
    assert.equal(colLineProps.title.style?.color, "#1D4ED8");
    assert.equal(colLineProps.title.style?.fontWeight, "bold");

    const valAxis = colLineProps.axes?.["value"];
    assert.ok(valAxis?.kind === "value");
    assert.equal(valAxis.reversed, true);
    assert.equal(valAxis.crosses, "min");
    assert.equal(valAxis.numberFormat, "$#,##0");
    assert.equal(valAxis.minorUnit, 5);

    const colGroup = colLineProps.groups[0]!;
    assert.ok(colGroup.kind === "column");
    assert.equal(colGroup.stacking, undefined);
    assert.equal(colGroup.gapWidth, 80);
    assert.equal(colGroup.overlap, -15);
    assert.ok(colGroup.dataLabels);
    assert.equal(colGroup.dataLabels.style?.textDecoration, "underline");
    const primarySeries = colGroup.series[0]!;
    assert.ok(primarySeries.dataLabels);
    assert.deepEqual(
      { ...primarySeries.dataLabels.style },
      {
        fontSize: "14pt",
        letterSpacing: 1,
      },
    );
    const pointOverride = primarySeries.points?.[1]?.dataLabels;
    assert.ok(pointOverride);
    assert.equal(pointOverride.style?.fontWeight, "bold");
    assert.equal(pointOverride.style?.textTransform, "none");
    assert.equal(pointOverride.style?.textDecoration, "none");
    assert.equal(pointOverride.style?.letterSpacing, 0);
    assert.equal(pointOverride.style?.lang, "fr-FR");
    assert.equal(pointOverride.style?.fontSize, undefined);
    assert.equal(primarySeries.points?.[1]?.color, "#DC2626");
    assert.equal(pointOverride.style?.color, "#FFFFFF");
    assert.equal(primarySeries.points?.[3]?.dataLabels, false);
    assert.equal(primarySeries.trendlines?.length, 1);
    assert.equal(primarySeries.trendlines?.[0]?.type, "polynomial");
    assert.equal(primarySeries.errorBars?.type, "fixed");
    assert.equal(primarySeries.errorBars?.endCap, false);
    assert.equal(colGroup.series[1]?.dataLabels, false);

    // An inherited color follows edits to the group while the point keeps its own color.
    const lineGroup = colLineProps.groups[1]!;
    assert.ok(lineGroup.kind === "line");
    colLineNode.set({
      groups: [
        {
          ...colGroup,
          dataLabels: {
            ...colGroup.dataLabels,
            style: { ...colGroup.dataLabels.style, color: "#421965" },
          },
          series: [
            {
              ...primarySeries,
              points: {
                ...primarySeries.points,
                1: {
                  ...primarySeries.points?.[1],
                  color: "#16A34A",
                },
              },
            },
            colGroup.series[1],
          ],
        },
        lineGroup,
      ],
    });

    // Chart 2 (scatter): verify manualLayout, interior crossesAt & autoZero, trendlines, and XY error bars
    const { props: scatterProps } = chartAt(imported.document, 1);
    assert.ok(scatterProps.plotArea !== undefined);
    const scatterGroup = scatterProps.groups[0]!;
    assert.ok(scatterGroup.kind === "scatter");
    assert.equal(scatterGroup.series[0]?.trendlines?.length, 4);
    assert.equal(scatterGroup.series[0]?.errorBars?.x?.type, "custom");
    assert.equal(scatterGroup.series[0]?.errorBars?.y?.type, "standardError");

    const resolution = await resolveDocument(imported.document);
    const reemitted = await emit(resolution, { embedFonts: "subset" });
    const painted = await paint(resolution);
    for (const page of painted.pages) {
      assert.deepEqual(page.errors, []);
      assert.ok(page.png instanceof Uint8Array);
    }

    const validation = await validatePptx(reemitted.pptx);
    assert.deepEqual(validation.errors, []);

    const chart1Xml = strFromU8(
      unzipSync(reemitted.pptx)["ppt/charts/chart1.xml"]!,
    );
    assert.ok(chart1Xml.includes("<c:layout/>"));
    assert.ok(!chart1Xml.includes("<c:manualLayout>"));
    const pointLabelsXml = [
      ...chart1Xml.matchAll(/<c:dLbl>[\s\S]*?<\/c:dLbl>/gu),
    ];
    assert.match(pointLabelsXml[0]?.[0] ?? "", /sz="1400"/u);
    assert.match(pointLabelsXml[0]?.[0] ?? "", /val="FFFFFF"/u);
    assert.match(chart1Xml, /val="421965"/u);
    assert.match(painted.pages[0]?.svg ?? "", /#421965/iu);

    const generate = createCodegen(documentCapabilities);
    await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
      (["vanilla", "react"] as const).map((target) => ({
        scenarioId: "chart-label-style",
        originLabel: "roundtrip-imported",
        result: generate(imported.document, { target }),
        assertRebuilt: (_validation, pptx) => {
          const rebuilt = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
          assert.deepEqual(
            rebuilt.match(/<c:dLbls>[\s\S]*?<\/c:dLbls>/gu),
            chart1Xml.match(/<c:dLbls>[\s\S]*?<\/c:dLbls>/gu),
          );
        },
      })),
      ["chart-label-style"],
      "roundtrip-imported",
    );

    const fileColLine = validation.slides[0]?.objects[0]?.chart;
    assert.ok(fileColLine);
    assert.equal(fileColLine.series[0]?.trendlines?.length, 1);
    assert.equal(fileColLine.series[0]?.trendlines?.[0]?.type, "polynomial");
    assert.equal(fileColLine.series[0]?.errorBars?.[0]?.type, "fixed");
    assert.equal(fileColLine.series[0]?.errorBars?.[0]?.endCap, false);
    assert.equal(fileColLine.series[1]?.trendlines, undefined);
    assert.equal(fileColLine.series[1]?.errorBars, undefined);
    assert.equal(
      fileColLine.seriesDataLabels?.find((entry) => entry.seriesIndex === 1)
        ?.dataLabels,
      false,
    );

    const fileScatter = validation.slides[1]?.objects[0]?.chart;
    assert.ok(fileScatter);
    assert.equal(fileScatter.series[0]?.trendlines?.length, 4);
    assert.equal(fileScatter.series[0]?.errorBars?.length, 2);
  });

  it("retains scatter data and active point styles when native files also style disabled channels", async () => {
    const series = { name: "Samples", x: [1, 2], y: [2, 3] };
    const pptx = await buildChartDeck({
      style: { width: 600, height: 320 },
      groups: [
        {
          kind: "scatter",
          data: { kind: "xy" },
          series: [
            {
              ...series,
              points: { 0: { marker: { symbol: "square", fill: "#AABBCC" } } },
            },
          ],
        },
        {
          kind: "scatter",
          data: { kind: "xy" },
          line: "straight",
          markers: false,
          series: [
            {
              ...series,
              points: { 0: { line: { color: "#225588" } } },
            },
          ],
        },
      ],
    });
    const part = "ppt/charts/chart1.xml";
    const entries = unzipSync(pptx);
    const xml = strFromU8(entries[part]!)
      .replace(
        "</c:marker></c:dPt>",
        '</c:marker><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="ABBCCA"/></a:solidFill></a:ln></c:spPr></c:dPt>',
      )
      .replace(
        '<c:idx val="0"/><c:spPr><a:ln w="9525">',
        '<c:idx val="0"/><c:marker><c:symbol val="triangle"/></c:marker><c:spPr><a:ln w="9525">',
      );
    const imported = await importPptx(
      zipSync({ ...entries, [part]: strToU8(xml) }),
    );
    const groups = chartAt(imported.document, 0).props.groups;
    assert.equal(groups.length, 2);
    assert.deepEqual(
      imported.report.diagnostics.map((d) => [
        d.code,
        d.disposition,
        d.location.xpath,
      ]),
      [
        [
          "unsupported-mechanism",
          "omitted",
          "/c:chartSpace/c:chart/c:plotArea/c:scatterChart[1]/c:ser/c:dPt/c:spPr/a:ln",
        ],
        [
          "unsupported-mechanism",
          "omitted",
          "/c:chartSpace/c:chart/c:plotArea/c:scatterChart[2]/c:ser/c:dPt/c:marker",
        ],
      ],
    );
    const generate = createCodegen(documentCapabilities);
    await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
      (["vanilla", "react"] as const).map((target) => ({
        scenarioId: "scatter-point-channels",
        originLabel: "roundtrip-imported",
        result: generate(imported.document, { target }),
        assertRebuilt(validation, bytes) {
          const fileChart = validation.slides[0]?.objects[0]?.chart;
          assert.deepEqual(
            fileChart?.series.map((item) => [item.x, item.y]),
            [
              [
                [1, 2],
                [2, 3],
              ],
              [
                [1, 2],
                [2, 3],
              ],
            ],
          );
          const rebuilt = strFromU8(unzipSync(bytes)[part]!);
          assert.match(
            rebuilt,
            /<c:symbol val="square"\/><c:spPr><a:solidFill><a:srgbClr val="AABBCC"/u,
          );
          assert.match(
            rebuilt,
            /<c:dPt><c:idx val="0"\/><c:spPr><a:ln[^>]*><a:solidFill><a:srgbClr val="225588"/u,
          );
        },
      })),
      ["scatter-point-channels"],
      "roundtrip-imported",
    );
  });

  it("retains the inherited marker geometry when a point clears its fill", async () => {
    const series = {
      name: "Sales",
      marker: { symbol: "diamond", size: 12, fill: "#882211" },
      points: {
        0: { marker: { fill: "none", line: { color: "#ABCDEF", width: 2 } } },
      },
    } as const;
    const groups = [
      {
        kind: "line",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [{ ...series, values: [1, 2] }],
      },
      {
        kind: "scatter",
        data: { kind: "xy" },
        series: [{ ...series, x: [1, 2], y: [1, 2] }],
      },
    ] as const;
    for (const group of groups) {
      const authored = deck({ width: 500, height: 300 }).append(
        slide({ id: "s1" }).append(
          chart({
            style: { width: 500, height: 300, fontFamily: jostFont },
            groups: [group],
          }),
        ),
      );
      const resolved = await resolveDocument(authored);
      const exported = await emit(resolved, { embedFonts: "subset" });
      const imported = await importPptx(exported.pptx);
      assert.deepEqual(imported.report.diagnostics, []);
      const painted = await paint(resolved);
      const restored = await paint(await resolveDocument(imported.document));
      assert.deepEqual(painted.pages[0]?.errors, []);
      assert.deepEqual(restored.pages[0]?.errors, []);
      const marker = /<[^>]+stroke="#ABCDEF"[^>]*>/u;
      const authoredGlyph = painted.pages[0]?.svg?.match(marker)?.[0] ?? "";
      assert.match(authoredGlyph, /<path [^>]*fill="none"/u);
      assert.equal(restored.pages[0]?.svg?.match(marker)?.[0], authoredGlyph);
    }
  });

  it("preserves an unpainted frame stroke with native width and dash settings", async () => {
    const pptx = await buildChartDeck({
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["Q1"] },
          series: [{ name: "Sales", values: [2] }],
        },
      ],
      style: { width: 600, height: 320 },
      plotArea: { border: "none" },
    });
    const entries = unzipSync(pptx);
    const part = "ppt/charts/chart1.xml";
    const frame = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>";
    const xml = strFromU8(entries[part]!).replace(
      frame,
      '<c:spPr><a:ln w="19050"><a:noFill/><a:prstDash val="dash"/></a:ln></c:spPr></c:plotArea>',
    );
    assert.ok(xml.includes('<a:prstDash val="dash"/>'));
    const imported = await importPptx(
      zipSync({ ...entries, [part]: strToU8(xml) }),
    );
    assert.equal(chartAt(imported.document, 0).props.plotArea?.border, "none");
    assert.deepEqual(imported.report.diagnostics, []);
    const rebuilt = await emit(await resolveDocument(imported.document));
    assert.ok(strFromU8(unzipSync(rebuilt.pptx)[part]!).includes(frame));
  });

  it("locates unsupported chart shape fills and retains chart data", async () => {
    const pptx = await buildChartDeck({
      id: "unconsumed-sppr",
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 600,
        height: 320,
      },
      legend: "bottom",
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [{ name: "S", values: [1, 2] }],
        },
      ],
    });
    const entries = unzipSync(pptx);
    const baseChartXml = strFromU8(entries["ppt/charts/chart1.xml"]!);

    const pattern = '<a:pattFill prst="pct25"/>';

    const chartXml = baseChartXml
      .replaceAll(
        "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>",
        `<c:spPr>${pattern}</c:spPr>`,
      )
      .replace("</c:plotArea>", `<c:spPr>${pattern}</c:spPr></c:plotArea>`)
      .replace("</c:legend>", `<c:spPr>${pattern}</c:spPr></c:legend>`)
      .replace("</c:ser>", `<c:spPr>${pattern}</c:spPr></c:ser>`);
    const { document, report } = await importPptx(
      zipSync({ ...entries, "ppt/charts/chart1.xml": strToU8(chartXml) }),
    );
    const chartDiagnostics = report.diagnostics.filter(
      (diagnostic) => diagnostic.location.part === "ppt/charts/chart1.xml",
    );
    assert.deepEqual(
      chartDiagnostics
        .map((diagnostic) => [
          diagnostic.code,
          "localName" in diagnostic ? diagnostic.localName : undefined,
          "mechanismHint" in diagnostic ? diagnostic.mechanismHint : undefined,
          diagnostic.location.xpath,
        ])
        .sort((a, b) => String(a[3]).localeCompare(String(b[3]))),
      [
        "/c:chartSpace/c:chart/c:legend/c:spPr/a:pattFill",
        "/c:chartSpace/c:chart/c:plotArea/c:barChart/c:ser/c:spPr/a:pattFill",
        "/c:chartSpace/c:chart/c:plotArea/c:spPr/a:pattFill",
        "/c:chartSpace/c:spPr/a:pattFill",
      ].map((xpath) => [
        "unsupported-mechanism",
        "pattFill",
        "chart-shape-fill",
        xpath,
      ]),
    );
    const group = chartAt(document, 0).props.groups[0];
    assert.equal(group?.kind, "column");
    assert.deepEqual(group.series[0]?.values, [1, 2]);
  });

  it("omits the private inverted fill while retaining the standard series and point settings", async () => {
    const pptx = await buildChartDeck({
      groups: [
        {
          kind: "bar",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [
            {
              name: "Units",
              values: [-3, -6],
              invertIfNegative: true,
              points: { 1: { invertIfNegative: false } },
            },
          ],
        },
      ],
    });
    const entries = unzipSync(pptx);
    const part = "ppt/charts/chart1.xml";
    const ns = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
    const extension = `<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}"><c14:invertSolidFillFmt xmlns:c14="${ns}"><c14:spPr><a:solidFill><a:srgbClr val="CC0011"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>`;
    const xml = strFromU8(entries[part]!).replace(
      "</c:ser>",
      extension + "</c:ser>",
    );
    const imported = await importPptx(
      zipSync({ ...entries, [part]: strToU8(xml) }),
    );
    const diagnostics = imported.report.diagnostics.filter(
      (item) => item.location.part === part,
    );
    assert.equal(diagnostics.length, 1);
    assert.equal(diagnostics[0]?.code, "unsupported-mechanism");
    assert.equal(
      diagnostics[0]?.location.xpath,
      `/c:chartSpace/c:chart/c:plotArea/c:barChart/c:ser/c:extLst/c:ext/{${ns}}invertSolidFillFmt`,
    );
    const rebuilt = strFromU8(
      unzipSync((await emit(await resolveDocument(imported.document))).pptx)[
        part
      ]!,
    );
    assert.doesNotMatch(rebuilt, /invertSolidFillFmt/);
    assert.match(
      rebuilt,
      /<c:invertIfNegative val="1"\/><c:dPt><c:idx val="1"\/><c:invertIfNegative val="0"\/>/,
    );
  });

  it("retains line and text effects while omitting point, marker and analysis fills", async () => {
    const pptx = await buildChartDeck({
      style: { width: 600, height: 320, fontFamily: jostFont },
      title: {
        text: "Report",
        style: { color: "#112233", textStroke: { color: "#445566", width: 2 } },
      },
      groups: [
        {
          kind: "line",
          data: { kind: "shared-categories", categories: ["A", "B", "C"] },
          series: [
            {
              name: "Editable",
              values: [2, 3, 5],
              marker: { symbol: "diamond", line: { color: "#010101" } },
              points: {
                0: {
                  line: { color: "#020202", dash: "dash" },
                  marker: { symbol: "star", line: { color: "#030303" } },
                },
                1: { marker: { symbol: "circle", fill: "#AA7711" } },
              },
              trendlines: [{ type: "linear", line: { color: "#040404" } }],
              errorBars: {
                type: "fixed",
                value: 0.5,
                line: { color: "#050505" },
              },
            },
          ],
        },
      ],
    });
    const entries = unzipSync(pptx);
    const chartPart = "ppt/charts/chart1.xml";
    const original = await importPptx(pptx);
    const originalChart = chartAt(original.document, 0).props;
    assert.deepEqual(
      original.report.diagnostics.filter((d) => d.location.part === chartPart),
      [],
    );
    assert.ok(typeof originalChart.title === "object");
    assert.equal(originalChart.title?.style?.color, "#112233");
    assert.ok(typeof originalChart.title.style?.textStroke === "object");
    assert.equal(originalChart.title?.style?.textStroke?.color, "#445566");
    const image =
      '<a:blipFill><a:blip r:embed="rId99"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>';
    const pattern =
      '<a:pattFill prst="pct25"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr></a:pattFill>';
    const cases = [
      ["010101", image, "marker", "blipFill"],
      ["020202", pattern, "dPt[1]", "pattFill"],
      ["030303", image, "dPt[1]/c:marker", "blipFill"],
      ["040404", pattern, "trendline", "pattFill"],
      ["050505", pattern, "errBars", "pattFill"],
    ] as const;
    let xml = strFromU8(entries[chartPart]!);
    for (const [color, fill] of cases) {
      const line = `<a:ln w="9525"><a:solidFill><a:srgbClr val="${color}"/>`;
      assert.ok(xml.includes(`<c:spPr>${line}`), color);
      xml = xml.replace(`<c:spPr>${line}`, `<c:spPr>${fill}${line}`);
    }
    const { document, report } = await importPptx(
      zipSync({ ...entries, [chartPart]: strToU8(xml) }),
    );
    const diagnostics = report.diagnostics.filter(
      (d) => d.location.part === chartPart,
    );
    const seriesPath = "/c:chartSpace/c:chart/c:plotArea/c:lineChart/c:ser";
    assert.deepEqual(
      diagnostics
        .map((d) => ({
          code: d.code,
          namespaceUri: "namespaceUri" in d ? d.namespaceUri : undefined,
          localName: "localName" in d ? d.localName : undefined,
          mechanismHint: "mechanismHint" in d ? d.mechanismHint : undefined,
          xpath: d.location.xpath,
        }))
        .sort((a, b) => String(a.xpath).localeCompare(String(b.xpath))),
      cases
        .map(([, , host, fill]) => ({
          code: "unsupported-mechanism",
          namespaceUri: "http://schemas.openxmlformats.org/drawingml/2006/main",
          localName: fill,
          mechanismHint: "chart-shape-fill",
          xpath: `${seriesPath}/c:${host}/c:spPr/a:${fill}`,
        }))
        .sort((a, b) => a.xpath.localeCompare(b.xpath)),
    );
    assert.deepEqual(chartAt(document, 0).props, originalChart);
    const rebuilt = await emit(await resolveDocument(document));
    const validation = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validation.errors, []);
    assert.deepEqual(
      validation.slides[0]?.objects[0]?.chart?.series[0]?.values,
      [2, 3, 5],
    );
  });
});

it("roundtrips visible custom point text without automatic label flags", async () => {
  const pptx = await buildChartDeck(
    {
      style: { width: 600, height: 320, fontFamily: jostFont },
      groups: [
        {
          kind: "pie",
          data: { kind: "shared-categories", categories: ["First", "Second"] },
          dataLabels: { leaderLines: true },
          series: [
            {
              name: "Series",
              values: [1, 7],
              points: {
                0: {
                  dataLabels: {
                    text: "<1%\nMeasured",
                    numberFormat: "0%",
                    style: { color: "#C01957", fontWeight: "bold" },
                  },
                },
                1: { dataLabels: { text: "<1%" } },
              },
            },
          ],
        },
      ],
    },
    { embedFonts: "subset" },
  );
  const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
  assert.match(
    xml,
    /<c:dLbl><c:idx[^>]*\/><c:tx><c:rich>[\s\S]*?<a:p>[\s\S]*?&lt;1%<\/a:t>[\s\S]*?<\/a:p><a:p>[\s\S]*?Measured<\/a:t>[\s\S]*?<\/c:tx><c:numFmt[\s\S]*?<c:showVal val="1"\/>/u,
  );
  const plainPoint =
    xml.match(/<c:dLbl><c:idx val="1"\/>([\s\S]*?)<\/c:dLbl>/u)?.[1] ?? "";
  assert.match(plainPoint, /<a:t>&lt;1%<\/a:t>/u);
  assert.match(plainPoint, /<c:showVal val="1"\/>/u);
  assert.match(xml, /<c:showLeaderLines val="1"\/>/u);
  assert.deepEqual((await validatePptx(pptx)).errors, []);
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const group = chartAt(imported.document, 0).props.groups[0]!;
  assert.equal(group.kind, "pie");
  const label = group.series[0]?.points?.[0]?.dataLabels;
  assert.deepEqual(structuredClone(label), {
    text: "<1%\nMeasured",
    numberFormat: "0%",
    style: { color: "#C01957", fontWeight: "bold" },
  });
  assert.deepEqual(structuredClone(group.series[0]?.points?.[1]?.dataLabels), {
    text: "<1%",
  });
  const labels = group.series[0]?.dataLabels;
  assert.ok(labels);
  assert.equal(labels.leaderLines, true);
  const resolution = await resolveDocument(imported.document);
  const painted = await paint(resolution);
  assert.deepEqual(painted.pages[0]?.errors, []);
  assert.match(painted.pages[0]?.svg ?? "", /#C01957/iu);

  const reemitted = strFromU8(
    unzipSync((await emit(resolution)).pptx)["ppt/charts/chart1.xml"]!,
  );
  const generate = createCodegen(documentCapabilities);
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "custom-point-label",
      originLabel: "roundtrip-imported",
      result: generate(imported.document, { target }),
      assertRebuilt: async (_validation, rebuiltPptx) => {
        const reimported = await importPptx(rebuiltPptx);
        assert.deepEqual(
          seriesOf(chartAt(reimported.document, 0).props.groups[0])[0]?.points,
          group.series[0]?.points,
        );
        const rebuilt = strFromU8(
          unzipSync(rebuiltPptx)["ppt/charts/chart1.xml"]!,
        );
        assert.deepEqual(
          rebuilt.match(/<c:dLbls>[\s\S]*?<\/c:dLbls>/gu),
          reemitted.match(/<c:dLbls>[\s\S]*?<\/c:dLbls>/gu),
        );
      },
    })),
    ["custom-point-label"],
    "roundtrip-imported",
  );
});

it("keeps paragraph and pie label edits independent after rebuilding authored and imported slides", async () => {
  const points = {
    0: { dataLabels: { text: "<1%" } },
    1: { dataLabels: { percent: true } },
  };
  const caption = paragraph(
    [
      span("Share", { style: { color: "#135724" } }),
      span(" today", { style: { color: "#246813", textDecoration: "none" } }),
    ],
    { style: { marginLeft: 20, indent: -10, textDecoration: "underline" } },
  );
  const captionBox = text(caption, {
    style: {
      position: "absolute",
      left: 40,
      top: 20,
      width: 300,
      height: 60,
      padding: 0,
    },
  });
  const pie = chart({
    style: { position: "absolute", left: 20, top: 90, width: 600, height: 320 },
    legend: false,
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A", "B", "C"] },
        series: [
          {
            name: "Share",
            values: [1, 3, 6],
            points,
            dataLabels: { leaderLines: true },
          },
        ],
      },
    ],
  });
  const direct = deck({
    width: 640,
    height: 420,
    theme: { fonts: { major: jostFont, minor: jostFont } },
  }).append(slide({ id: "summary" }).append(captionBox, pie));
  const authored = (await emit(await resolveDocument(direct))).pptx;
  const files = unzipSync(authored);
  const slidePart = "ppt/slides/slide1.xml";
  const chartPart = "ppt/charts/chart1.xml";
  // The external producer sets paragraph geometry and strike at list level, then clears only strike on one run.
  files[slidePart] = strToU8(
    strFromU8(files[slidePart]!).replace(
      /<a:lstStyle\s*\/>[\s\S]*?<\/p:txBody>/u,
      `<a:lstStyle><a:lvl1pPr marL="190500" indent="-95250"><a:defRPr strike="sngStrike"/></a:lvl1pPr></a:lstStyle>
    <a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="135724"/></a:solidFill></a:rPr><a:t>Share</a:t></a:r>
    <a:r><a:rPr strike="noStrike"><a:solidFill><a:srgbClr val="246813"/></a:solidFill></a:rPr><a:t> today</a:t></a:r></a:p></p:txBody>`,
    ),
  );
  // An explicit false matching the inactive series baseline must leave point 2 free to inherit a later edit.
  files[chartPart] = strToU8(
    strFromU8(files[chartPart]!).replace(
      "</c:dLbl>",
      '</c:dLbl><c:dLbl><c:idx val="2"/><c:showCatName val="0"/></c:dLbl>',
    ),
  );
  const foreign = zipSync(files);
  const externalFile = await validatePptx(foreign);
  assert.deepEqual(externalFile.errors, []);
  const extraLabel =
    externalFile.slides[0]?.objects[1]?.chart?.seriesDataLabels?.[0]
      ?.pointDataLabels?.[2];
  assert.ok(extraLabel);
  assert.equal(extraLabel.category, false);
  const imported = await importPptx(foreign);
  assert.deepEqual(imported.report.diagnostics, []);
  assert.deepEqual(
    structuredClone(
      seriesOf(chartAt(imported.document, 0).props.groups[0])[0]?.points,
    ),
    points,
  );

  async function verifyEdits(
    bytes: Uint8Array,
    decoration: readonly [string, string],
  ) {
    const rebuilt = await importPptx(bytes);
    assert.deepEqual(rebuilt.report.diagnostics, []);
    const box = slideAt(rebuilt.document, 0).children[0];
    assert.ok(box instanceof CommonNode && box.kind === "text");
    const para = box.children[0];
    assert.ok(para instanceof CommonNode && para.kind === "paragraph");
    const style = para.props["style"] as Record<string, unknown>;
    assert.deepEqual([style["marginLeft"], style["indent"]], [20, -10]);
    para.style({ indent: 5 });
    const { node, props } = chartAt(rebuilt.document, 0);
    const group = props.groups[0];
    assert.equal(group?.kind, "pie");
    const series = group.series[0]!;
    assert.deepEqual(structuredClone(series.points), points);
    assert.ok(series.dataLabels && series.dataLabels.leaderLines);
    const dataLabels = { ...series.dataLabels, category: true };
    node.set({ groups: [{ ...group, series: [{ ...series, dataLabels }] }] });
    // Generated projects emit unembedded fonts by default; supply the same face for the preview.
    assert.ok(rebuilt.document instanceof DeckContainer);
    for (const master of rebuilt.document.masters) {
      if (isTheme(master.theme))
        master.theme.set({ fonts: { major: jostFont, minor: jostFont } });
    }
    const resolution = await resolveDocument(rebuilt.document);
    const painted = await paint(resolution);
    assert.deepEqual(painted.pages[0]?.errors, []);
    const svg = painted.pages[0]!.svg!;
    assert.match(svg, /fill="#135724"[^>]*transform="translate\(65 /u);
    assert.match(svg, /<rect [^>]*fill="#135724"/u);
    assert.doesNotMatch(svg, /<rect [^>]*fill="#246813"/u);
    assert.equal(svg.match(/<polyline\b/gu)?.length, 3);
    const edited = (await emit(resolution)).pptx;
    const file = await validatePptx(edited);
    assert.deepEqual(file.errors, []);
    const objects = file.slides[0]!.objects;
    assert.deepEqual(objects[0]?.boxEmu, {
      x: 381000,
      y: 190500,
      width: 2857500,
      height: 571500,
    });
    const labels = objects[1]?.chart?.seriesDataLabels?.[0];
    assert.ok(
      labels?.dataLabels &&
        labels.dataLabels.category &&
        labels.dataLabels.leaderLines,
    );
    assert.deepEqual(labels.pointDataLabels?.[1], {
      value: false,
      percent: true,
    });
    const xml = new DOMParser().parseFromString(
      strFromU8(unzipSync(edited)[slidePart]!),
      "application/xml",
    );
    const pPr = xml.getElementsByTagName("a:pPr").item(0);
    assert.deepEqual(
      [pPr?.getAttribute("marL"), pPr?.getAttribute("indent")],
      ["190500", "47625"],
    );
    const runs = Array.from(xml.getElementsByTagName("a:r"), (run) => {
      const attrs = run.getElementsByTagName("a:rPr").item(0);
      return [
        run.getElementsByTagName("a:t").item(0)?.textContent,
        attrs?.getAttribute("u"),
        attrs?.getAttribute("strike"),
      ];
    });
    assert.deepEqual(runs, [
      ["Share", ...decoration],
      [" today", "none", "noStrike"],
    ]);
  }

  const generate = createCodegen(documentCapabilities);
  for (const [originLabel, document, decoration] of [
    ["direct", direct, ["sng", "noStrike"]],
    ["roundtrip-imported", imported.document, ["none", "sngStrike"]],
  ] as const) {
    await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
      (["vanilla", "react"] as const).map((target) => ({
        scenarioId: "editable-pie-summary",
        originLabel,
        result: generate(document, { target }),
        assertRebuilt: (_file, bytes) => verifyEdits(bytes, decoration),
      })),
      ["editable-pie-summary"],
      originLabel,
    );
  }
});

it("preserves explicit point label switches when the series switch changes", async () => {
  const seed = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [{ name: "S", values: [1, 2], dataLabels: { percent: true } }],
      },
    ],
  });
  const parts = unzipSync(seed);
  const part = "ppt/charts/chart1.xml";
  const local =
    '<c:dLbl><c:idx val="0"/><c:showPercent val="1"/></c:dLbl><c:dLbl><c:idx val="1"/><c:dLblPos val="ctr"/></c:dLbl>';
  parts[part] = strToU8(
    strFromU8(parts[part]!).replace("<c:dLbls>", "<c:dLbls>" + local),
  );
  const original = await importPptx(zipSync(parts));
  const reemitted = await emit(await resolveDocument(original.document));
  const imported = await importPptx(reemitted.pptx);
  const { node, props } = chartAt(imported.document, 0);
  const group = props.groups[0]!;
  assert.equal(group.kind, "pie");
  const series = group.series[0]!;
  assert.deepEqual(structuredClone(series.points), {
    0: { dataLabels: { percent: true } },
    1: { dataLabels: { position: "center" } },
  });
  node.set({
    groups: [
      { ...group, series: [{ ...series, dataLabels: { percent: false } }] },
    ],
  });
  const rebuilt = await validatePptx(
    (await emit(await resolveDocument(imported.document))).pptx,
  );
  const labels =
    rebuilt.slides[0]?.objects[0]?.chart?.seriesDataLabels?.[0]
      ?.pointDataLabels;
  assert.ok(labels?.[0] && labels[0].percent);
  assert.ok(labels[1] && !labels[1].percent);
});

it("preserves label inheritance when editing imported point text and series flags", async () => {
  const format = {
    position: "center",
    numberFormat: "0.0",
    separator: " | ",
    style: { color: "#C01957" },
  } as const;
  const doc = deck({ width: 640, height: 360 }).append(
    slide({ id: "s1" }).append(
      chart({
        style: { width: 600, height: 320 },
        groups: [
          {
            kind: "pie",
            data: {
              kind: "shared-categories",
              categories: ["A", "B", "C", "D"],
            },
            dataLabels: { category: true },
            series: [
              {
                name: "Series",
                values: [1, 2, 3, 4],
                dataLabels: { percent: false },
                points: {
                  0: { dataLabels: { percent: false } },
                  1: { color: "#109A76", dataLabels: { percent: false } },
                  2: { dataLabels: { category: false } },
                  3: {
                    dataLabels: {
                      ...format,
                      text: "Manual",
                      value: true,
                      seriesName: true,
                      category: false,
                    },
                  },
                },
              },
            ],
          },
        ],
      }),
    ),
  );
  const generate = createCodegen(documentCapabilities);
  for (const target of ["vanilla", "react"] as const) {
    const generated = generate(doc, { target });
    const source = generated.files[generated.entry];
    assert.ok(typeof source === "string");
    assert.match(source, /"0":\s*\{\s*dataLabels:\s*\{\s*percent:\s*false/u);
  }

  const imported = await importPptx(
    (await emit(await resolveDocument(doc))).pptx,
  );
  assert.deepEqual(imported.report.diagnostics, []);
  const { node, props } = chartAt(imported.document, 0);
  const group = props.groups[0];
  assert.equal(group?.kind, "pie");
  const series = group.series[0]!;
  assert.deepEqual(structuredClone(series.points), {
    1: { color: "#109A76" },
    2: { dataLabels: { category: false } },
    3: { dataLabels: { text: "Manual", ...format } },
  });

  const point = series.points?.[3];
  assert.ok(point?.dataLabels);
  const { text, ...remainingFormat } = point.dataLabels;
  assert.equal(text, "Manual");
  node.set({
    groups: [
      {
        ...group,
        series: [
          {
            ...series,
            dataLabels: { ...series.dataLabels, percent: true },
            points: {
              ...series.points,
              3: { ...point, dataLabels: remainingFormat },
            },
          },
        ],
      },
    ],
  });
  const edited = await emit(await resolveDocument(imported.document));
  const file = await validatePptx(edited.pptx);
  assert.deepEqual(file.errors, []);
  const labels = file.slides[0]?.objects[0]?.chart?.seriesDataLabels?.[0];
  assert.deepEqual(labels?.dataLabels, {
    value: false,
    category: true,
    percent: true,
  });
  assert.deepEqual(labels?.pointDataLabels, {
    2: { value: false, category: false },
    3: {
      value: false,
      position: "center",
      numberFormat: "0.0",
    },
  });
  const editedXml = strFromU8(unzipSync(edited.pptx)["ppt/charts/chart1.xml"]!);
  assert.doesNotMatch(editedXml, /<c:tx><c:rich>/u);
});

it("roundtrips leader lines enabled by one automatic point label", async () => {
  for (const chartKind of [{ kind: "pie" }, { kind: "doughnut" }] as const) {
    const { kind } = chartKind;
    const pointLabel = kind === "pie" ? { percent: true } : { value: true };
    const pptx = await buildChartDeck(
      {
        style: { width: 600, height: 320, fontFamily: jostFont },
        legend: false,
        groups: [
          {
            ...chartKind,
            data: { kind: "shared-categories", categories: ["A", "B"] },
            dataLabels: {
              value: true,
              leaderLines: true,
              style: { color: "#C01957" },
            },
            series: [
              {
                name: "Series",
                values: [3, 9],
                dataLabels: { value: false },
                points: { 0: { dataLabels: pointLabel } },
              },
            ],
          },
        ],
      },
      { embedFonts: "subset" },
    );
    const imported = await importPptx(pptx);
    assert.deepEqual(imported.report.diagnostics, []);
    const group = chartAt(imported.document, 0).props.groups[0];
    assert.equal(group?.kind, kind);
    const series = group.series[0];
    assert.deepEqual(
      structuredClone(series?.points?.[0]?.dataLabels),
      pointLabel,
    );
    assert.equal(series?.dataLabels && series.dataLabels.leaderLines, true);
    const resolution = await resolveDocument(imported.document);
    const preview = await paint(resolution);
    assert.deepEqual(preview.pages[0]?.errors, []);
    const svg = preview.pages[0]?.svg ?? "";
    assert.equal(
      [...svg.matchAll(/<path [^>]+fill="#C01957"[^>]+translate\(/giu)].length,
      kind === "pie" ? 3 : 1,
    );
    if (kind === "pie") assert.match(svg, /<polyline\b/u);
    for (const file of [pptx, (await emit(resolution)).pptx]) {
      const validation = await validatePptx(file);
      assert.deepEqual(validation.errors, []);
      const labels =
        validation.slides[0]?.objects[0]?.chart?.seriesDataLabels?.[0];
      assert.equal(labels?.dataLabels && labels.dataLabels.leaderLines, true);
    }
  }
});

it("keeps series leader lines available after all pie point labels are hidden", async () => {
  const pptx = await buildChartDeck(
    {
      style: { width: 600, height: 320, fontFamily: jostFont },
      legend: false,
      groups: [
        {
          kind: "pie",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [
            {
              name: "Series",
              values: [3, 9],
              dataLabels: {
                value: true,
                position: "outsideEnd",
                leaderLines: true,
              },
              points: { 0: { dataLabels: false }, 1: { dataLabels: false } },
            },
          ],
        },
      ],
    },
    { embedFonts: "subset" },
  );
  const original = await validatePptx(pptx);
  assert.deepEqual(original.errors, []);
  const labels = original.slides[0]?.objects[0]?.chart?.seriesDataLabels?.[0];
  assert.equal(labels?.dataLabels && labels.dataLabels.leaderLines, true);
  assert.deepEqual(labels?.pointDataLabels, { 0: false, 1: false });
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const { node, props } = chartAt(imported.document, 0);
  const group = props.groups[0];
  assert.equal(group?.kind, "pie");
  const series = group.series[0]!;
  assert.equal(series.dataLabels && series.dataLabels.leaderLines, true);
  const hidden = await paint(await resolveDocument(imported.document));
  assert.deepEqual(hidden.pages[0]?.errors, []);
  assert.doesNotMatch(hidden.pages[0]!.svg!, /<polyline\b/u);
  node
    .set({
      groups: [
        {
          ...group,
          series: [{ ...series, points: { 1: { dataLabels: false } } }],
        },
      ],
    })
    .style({ fontFamily: jostFont });
  const shown = await paint(await resolveDocument(imported.document));
  assert.deepEqual(shown.pages[0]?.errors, []);
  assert.equal(shown.pages[0]!.svg!.match(/<polyline\b/gu)?.length, 1);
});

it("distinguishes native default-true leader lines from disabled and absent settings", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [
          {
            name: "Sales",
            values: [1, 2],
            dataLabels: { leaderLines: true },
            points: { 1: { dataLabels: { percent: true } } },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[part]!)
    .replace('<c:showPercent val="1"/>', "<c:showPercent/>")
    .replace("<c:leaderLines/>", "");
  for (const [element, expected] of [
    ["<c:showLeaderLines/>", true],
    ['<c:showLeaderLines val="0"/>', false],
    ["", undefined],
  ] as const) {
    const xml = original.replace('<c:showLeaderLines val="1"/>', element);
    const imported = await importPptx(
      zipSync({ ...parts, [part]: strToU8(xml) }),
    );
    const group = chartAt(imported.document, 0).props.groups[0]!;
    assert.equal(group.kind, "pie");
    const series = group.series[0]!;
    const point = series.points?.[1]?.dataLabels;
    assert.equal(point && point.percent, true);
    assert.equal(series.dataLabels && series.dataLabels.leaderLines, expected);
  }
});

it("validates native leader lines against the effective labels of real series points", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [{ name: "Sales", values: [null, 0] }],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(files[part]!);
  const lines = '<c:showLeaderLines val="1"/>';
  const automatic = '<c:showPercent val="1"/>';
  const point = '<c:dLbl><c:idx val="1"/>' + automatic + "</c:dLbl>";
  const dynamic =
    '<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{30CB9EAC-FD4D-4142-A0DD-E3F806906752}" type="VALUE"><a:t/></a:fld></a:p></c:rich></c:tx>';
  const staticText =
    "<c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx>";
  for (const [group, series, count, cacheValue = "0"] of [
    [lines, point.replace(automatic, dynamic), 0],
    [lines, point.replace(automatic, dynamic), 1, ""],
    [
      lines,
      point.replace(automatic, dynamic).replace('idx val="1"', 'idx val="0"'),
      1,
    ],
    [lines, point.replace(automatic, dynamic.replace("VALUE", "XVALUE")), 1],
    [lines, point.replace(automatic, dynamic.replace("VALUE", "CELLRANGE")), 1],
    [
      lines,
      point.replace(automatic, dynamic.replace("VALUE", "PERCENTAGE")),
      1,
    ],
    [
      lines,
      point.replace(automatic, dynamic.replace("VALUE", "CATEGORYNAME")),
      0,
    ],
    [
      lines,
      point.replace(automatic, dynamic.replace("VALUE", "SERIESNAME")),
      0,
    ],
    [lines, point.replace(automatic, dynamic.replace("VALUE", "UNKNOWN")), 1],
    [lines, point.replace(automatic, "<c:delete/>" + dynamic), 1],
    [lines, point.replace(automatic, staticText), 0],
    [lines, point.replace(automatic, staticText.replace("Sales", "")), 1],
    [lines, point, 0],
    [point, lines, 0],
    [automatic, lines, 0],
    [point.replace('idx val="1"', 'idx val="2"') + lines, "", 1],
    [point + lines, point.replace(automatic, "<c:delete/>"), 1],
    [point + lines, point.replace(automatic, '<c:showPercent val="0"/>'), 1],
  ] as const) {
    const xml = original
      .replace("<c:v>0</c:v>", `<c:v>${cacheValue}</c:v>`)
      .replace(
        "<c:cat>",
        (series && `<c:dLbls>${series}</c:dLbls>`) + "<c:cat>",
      )
      .replace("</c:ser>", `</c:ser><c:dLbls>${group}</c:dLbls>`);
    const { errors } = await validatePptx(
      zipSync({ ...files, [part]: strToU8(xml) }),
    );
    assert.equal(
      errors.filter(({ code }) => code === "invalid-data-label-leader-lines")
        .length,
      count,
    );
  }
});

it("inherits the ordinary category and range switches independently across native label levels", async () => {
  const files = unzipSync(
    await buildChartDeck({
      style: { width: 600, height: 320 },
      groups: [
        {
          kind: "doughnut",
          data: { kind: "independent-categories" },
          series: [
            {
              name: "Ring",
              categories: ["A", "B"],
              values: [1, 2],
              dataLabels: { category: true },
            },
          ],
        },
      ],
    }),
  );
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(files[part]!);
  const ordinary = '<c:showCatName val="1"/>';
  const range = (on: boolean) =>
    `<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:showDataLabelsRange val="${on ? 1 : 0}"/></c:ext></c:extLst>`;
  const point = (flags: string) => `<c:dLbl><c:idx val="0"/>${flags}</c:dLbl>`;
  const lines = '<c:showLeaderLines val="1"/>';
  for (const [
    source,
    groupFlags,
    seriesFlags,
    expectedLevel,
    firstCategory = "A",
  ] of [
    ["series-category", lines + range(false), point(ordinary), "point"],
    ["series-category", lines + range(true), point(ordinary), "point"],
    ["series-category", lines, point(ordinary + range(false)), "none"],
    ["series-category", point(range(false)) + lines, point(ordinary), "point"],
    ["series-category", point(ordinary) + lines, point(range(false)), "point"],
    ["series-category", lines + range(false), ordinary, "series"],
    ["series-category", lines + range(true), ordinary, "series"],
    ["series-category", ordinary + lines, range(false), "group"],
    [
      "series-category",
      point(ordinary + range(false)) + lines,
      point(range(false)),
      "none",
    ],
    ["custom", lines, point(ordinary + range(false)), "point"],
    ["custom", point(ordinary) + lines, point(range(false)), "point"],
    ["custom", point(range(false)) + lines, point(ordinary), "point"],
    ["custom", lines, ordinary + range(false), "series"],
    ["custom", ordinary + lines, range(false), "group"],
    ["custom", lines, point(range(true)), "point", "Custom A"],
    [
      "series-category",
      point(range(true)) + lines,
      point('<c:showCatName val="0"/>'),
      "point",
    ],
    [
      "series-category",
      lines + range(true),
      '<c:showCatName val="0"/>',
      "group",
    ],
    [
      "series-category",
      point(range(true)) + lines,
      point(range(false)),
      "none",
    ],
  ] as const) {
    let xml = original
      .replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/gu, "")
      .replace("<c:cat>", `<c:dLbls>${seriesFlags}</c:dLbls><c:cat>`)
      .replace("</c:ser>", `</c:ser><c:dLbls>${groupFlags}</c:dLbls>`);
    if (source === "custom") {
      xml = xml
        .replace(
          "<c15:f>Sheet1!$A$2:$A$3</c15:f>",
          "<c15:f>Sheet1!$D$2:$D$3</c15:f>",
        )
        .replace(
          /<c15:dlblRangeCache>[\s\S]*?<\/c15:dlblRangeCache>/u,
          (cache) =>
            cache.replace(">A<", ">Custom A<").replace(">B<", ">Custom B<"),
        );
    }
    const bytes = zipSync({ ...files, [part]: strToU8(xml) });
    const file = await validatePptx(bytes);
    assert.equal(
      file.slides[0]?.objects[0]?.chart?.series[0]?.datalabelsRange?.source,
      source,
    );
    const { document } = await importPptx(bytes);
    const { node, props } = chartAt(document, 0);
    const group = props.groups[0];
    assert.equal(group?.kind, "doughnut");
    const series = group.series[0]!;
    if (source === "custom") {
      const categories =
        group.data.kind === "shared-categories"
          ? group.data.categories
          : "categories" in series && series.categories;
      assert.deepEqual(structuredClone(categories), [firstCategory, "B"]);
    }
    const labels =
      expectedLevel === "point"
        ? series.points?.[0]?.dataLabels
        : expectedLevel === "series"
          ? series.dataLabels
          : group.dataLabels;
    assert.equal(
      labels && labels.category,
      expectedLevel === "none" ? undefined : true,
    );
    assert.equal(
      group.dataLabels && group.dataLabels.leaderLines,
      expectedLevel === "none" ? undefined : true,
    );
    assert.deepEqual(
      file.errors.map(({ code }) => code),
      expectedLevel === "none" ? ["invalid-data-label-leader-lines"] : [],
    );
    if (expectedLevel === "point" && groupFlags === lines + range(true)) {
      assert.ok(group.dataLabels && group.dataLabels.category);
      node.set({
        groups: [
          { ...group, dataLabels: { ...group.dataLabels, category: false } },
        ],
      });
      const rebuilt = await validatePptx(
        (await emit(await resolveDocument(document))).pptx,
      );
      assert.deepEqual(rebuilt.errors, []);
      const chart = rebuilt.slides[0]?.objects[0]?.chart;
      assert.deepEqual(chart?.series[0]?.pointShowDataLabelsRange, { 0: true });
      const labels = chart?.seriesDataLabels?.[0]?.dataLabels;
      assert.ok(labels && labels.leaderLines);
    }
  }
});

it("projects a group category switch against each ring's own range formula", async () => {
  const parts = unzipSync(
    await buildChartDeck({
      style: { width: 600, height: 320 },
      groups: [
        {
          kind: "doughnut",
          data: { kind: "independent-categories" },
          dataLabels: { category: true },
          series: [
            { name: "First", categories: ["A"], values: [1] },
            { name: "Second", categories: ["B"], values: [2] },
          ],
        },
      ],
    }),
  );
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[part]!);
  const rangeSwitch = original.match(
    /<c:extLst><c:ext [^>]*><c15:showDataLabelsRange val="1"\/><\/c:ext><\/c:extLst>/u,
  )![0];
  const xml = original
    .replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/gu, "")
    .replace(
      "<c15:f>Sheet1!$A$2:$A$2</c15:f>",
      "<c15:f>Sheet1!$E$2:$E$2</c15:f>",
    )
    .replace(
      "<c:firstSliceAng",
      `<c:dLbls><c:showCatName val="1"/><c:showLeaderLines val="1"/>${rangeSwitch.replace('val="1"', 'val="0"')}</c:dLbls><c:firstSliceAng`,
    );
  const bytes = zipSync({ ...parts, [part]: strToU8(xml) });
  const file = await validatePptx(bytes);
  assert.deepEqual(
    file.slides[0]?.objects[0]?.chart?.series.map(
      (s) => s.datalabelsRange?.source,
    ),
    ["custom", "series-category"],
  );
  assert.deepEqual(file.errors, []);
  const group = chartAt((await importPptx(bytes)).document, 0).props.groups[0];
  assert.equal(group?.kind, "doughnut");
  assert.equal(group.dataLabels && group.dataLabels.category, true);
  assert.equal(group.series[0]?.dataLabels, undefined);
  assert.deepEqual(structuredClone(group.series[1]?.dataLabels), {
    category: false,
    leaderLines: false,
  });
});

it("validates independent ring leader lines against each ring's category range switch", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "doughnut",
        data: { kind: "independent-categories" },
        dataLabels: { leaderLines: true },
        series: [
          {
            name: "Point labels",
            categories: ["A", "B"],
            values: [2, 3],
            points: { 1: { dataLabels: { category: true } } },
          },
          {
            name: "Series labels",
            categories: ["C", "D"],
            values: [4, 5],
            dataLabels: { category: true },
            points: {
              0: { dataLabels: { category: false, numberFormat: "0.0" } },
            },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[part]!);
  assert.doesNotMatch(
    original,
    /<c:(?:showVal|showCatName|showSerName|showPercent) val="1"/u,
  );
  const enabled = '<c15:showDataLabelsRange val="1"/>';
  assert.equal(original.split(enabled).length - 1, 2);
  assert.deepEqual((await validatePptx(pptx)).errors, []);

  // A native range switch can override the series without a standard category switch.
  const standardOff = '<c:showCatName val="0"/>';
  for (const categoryFlag of [standardOff, ""]) {
    const xml = original.replace(
      /<c:dLbl><c:idx val="0"\/>[\s\S]*?<\/c:dLbl>/u,
      (label) => label.replace(standardOff, categoryFlag),
    );
    if (categoryFlag === "") assert.notEqual(xml, original);
    const bytes = zipSync({ ...parts, [part]: strToU8(xml) });
    assert.deepEqual((await validatePptx(bytes)).errors, []);
    const imported = await importPptx(bytes);
    const group = chartAt(imported.document, 0).props.groups[0];
    assert.equal(group?.kind, "doughnut");
    const labels = group.series[1]!.points?.[0]?.dataLabels;
    assert.ok(labels);
    assert.equal(labels.category, false);
    assert.equal(labels.numberFormat, "0.0");
  }

  const point = '<c:dLbl><c:idx val="1"/>';
  const invalidPoint = original.replace(point, '<c:dLbl><c:idx val="12"/>');
  const disabled = '<c15:showDataLabelsRange val="0"/>';
  for (const [xml, invalidSeries] of [
    [original.replaceAll(enabled, disabled), 2],
    [
      original
        .replaceAll(enabled, disabled)
        .replace(standardOff, "<c:showCatName/>"),
      2,
    ],
    [original.replace(point, point + '<c:delete val="1"/>'), 1],
    [
      original
        .replace(enabled, disabled)
        .replace(point, point + "<c:tx><c:rich><a:p/></c:rich></c:tx>"),
      1,
    ],
    [invalidPoint, 1],
  ] as const) {
    const file = await validatePptx(
      zipSync({ ...parts, [part]: strToU8(xml) }),
    );
    assert.equal(
      file.errors.filter(
        ({ code }) => code === "invalid-data-label-leader-lines",
      ).length,
      invalidSeries,
    );
  }
  const imported = await importPptx(
    zipSync({ ...parts, [part]: strToU8(invalidPoint) }),
  );
  assert.ok(
    imported.report.diagnostics.some(
      (issue) => issue.code === "invalid-xml-value" && issue.rawValue === "12",
    ),
  );
  const group = chartAt(imported.document, 0).props.groups[0];
  assert.equal(group?.kind, "doughnut");
  assert.equal(group.series[0]?.points, undefined);
  const rebuilt = await emit(await resolveDocument(imported.document));
  const file = await validatePptx(rebuilt.pptx);
  assert.deepEqual(file.errors, []);
  assert.deepEqual(
    file.slides[0]?.objects[0]?.chart?.seriesDataLabels?.map(
      ({ seriesIndex, dataLabels }) => [
        seriesIndex,
        dataLabels && dataLabels.leaderLines,
      ],
    ),
    [[1, true]],
  );
});

it("keeps series leader lines for a custom pie label with a native value field", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["First", "Second"] },
        series: [
          {
            name: "Series",
            values: [1, 7],
            dataLabels: { leaderLines: true },
            points: { 0: { dataLabels: { text: "custom " } } },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const xml = strFromU8(parts[part]!);
  assert.match(xml, /<a:t>custom <\/a:t>/u);
  parts[part] = strToU8(
    xml.replace(
      /(<a:t>custom <\/a:t><\/a:r>)/u,
      '$1<a:fld id="{30CB9EAC-FD4D-4142-A0DD-E3F806906752}" type="VALUE"><a:t>[VALUE]</a:t></a:fld>',
    ),
  );
  const imported = await importPptx(zipSync(parts));
  const group = chartAt(imported.document, 0).props.groups[0];
  assert.equal(group?.kind, "pie");
  const series = group.series[0];
  const label = series?.points?.[0]?.dataLabels;
  assert.deepEqual(structuredClone(label), { text: "custom 1" });
  assert.equal(series?.dataLabels && series.dataLabels.leaderLines, true);
  const rebuilt = await emit(await resolveDocument(imported.document));
  assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
  assert.match(
    strFromU8(unzipSync(rebuilt.pptx)[part]!),
    /<c:showLeaderLines val="1"\/>/u,
  );
});

it("retains pie leader lines only when a custom point label survives index validation", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["First", "Second"] },
        series: [
          {
            name: "Series",
            values: [1, 7],
            dataLabels: { leaderLines: true },
            points: {
              0: { dataLabels: { text: "Discarded" } },
              1: { dataLabels: { text: "Retained" } },
            },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[part]!);
  assert.match(original, /<c:dLbl><c:idx val="0"\/>/u);
  assert.match(original, /<c:dLbl><c:idx val="1"\/>/u);
  const invalidFirst = original.replace(
    '<c:dLbl><c:idx val="0"/>',
    '<c:dLbl><c:idx val="10"/>',
  );
  for (const scope of ["series", "group"]) {
    for (const hasValidSibling of [false, true]) {
      let xml = hasValidSibling
        ? invalidFirst
        : invalidFirst.replace(
            '<c:dLbl><c:idx val="1"/>',
            '<c:dLbl><c:idx val="11"/>',
          );
      if (scope === "group") {
        const labels = /<c:dLbls>[\s\S]*?<\/c:dLbls>/u.exec(xml)?.[0];
        assert.ok(labels);
        assert.match(xml, /<\/c:ser><c:firstSliceAng/u);
        xml = xml
          .replace(labels, "")
          .replace(
            "</c:ser><c:firstSliceAng",
            `</c:ser>${labels}<c:firstSliceAng`,
          );
      }
      parts[part] = strToU8(xml);
      const imported = await importPptx(zipSync(parts));
      const indexes = imported.report.diagnostics.flatMap((diagnostic) =>
        diagnostic.code === "invalid-xml-value" &&
        diagnostic.location.part === part
          ? [diagnostic.rawValue]
          : [],
      );
      assert.deepEqual(indexes, hasValidSibling ? ["10"] : ["10", "11"]);
      const group = chartAt(imported.document, 0).props.groups[0];
      assert.equal(group?.kind, "pie");
      const series = group.series[0];
      const label = series?.points?.[1]?.dataLabels;
      assert.equal(
        label && label.text,
        hasValidSibling ? "Retained" : undefined,
      );
      assert.equal(series?.points?.[10], undefined);
      const rebuilt = await emit(await resolveDocument(imported.document));
      const checked = await validatePptx(rebuilt.pptx);
      assert.deepEqual(checked.errors, []);
      const labels =
        checked.slides[0]?.objects[0]?.chart?.seriesDataLabels?.[0]?.dataLabels;
      assert.equal(
        labels && labels.leaderLines,
        hasValidSibling ? true : undefined,
      );
    }
  }
});

it("prunes invalid scatter point-label indexes while retaining the valid custom label", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "scatter",
        data: { kind: "xy" },
        series: [
          {
            name: "Series",
            x: [1, 7],
            y: [2, 3],
            points: {
              0: { dataLabels: { text: "Discarded" } },
              1: { dataLabels: { text: "Retained" } },
            },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[part]!);
  assert.match(original, /<c:dLbl><c:idx val="0"\/>/u);
  parts[part] = strToU8(
    original.replace('<c:dLbl><c:idx val="0"/>', '<c:dLbl><c:idx val="10"/>'),
  );
  const imported = await importPptx(zipSync(parts));
  assert.ok(
    imported.report.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "invalid-xml-value" &&
        diagnostic.location.part === part &&
        diagnostic.rawValue === "10",
    ),
  );
  const group = chartAt(imported.document, 0).props.groups[0];
  assert.equal(group?.kind, "scatter");
  const points = group.series[0]?.points;
  assert.equal(points?.[10], undefined);
  const label = points?.[1]?.dataLabels;
  assert.equal(label && label.text, "Retained");
  const rebuilt = await emit(await resolveDocument(imported.document));
  assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
});

it("preserves inherited leader lines only for doughnut series with visible labels", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "doughnut",
        data: { kind: "shared-categories", categories: ["First", "Second"] },
        series: [
          {
            name: "With a label",
            values: [1, 7],
            dataLabels: { value: false },
            points: { 0: { dataLabels: { text: "Sample" } } },
          },
          {
            name: "Without labels",
            values: [2, 3],
            dataLabels: { value: false },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const xml = strFromU8(parts[part]!);
  assert.match(xml, /<\/c:ser><c:firstSliceAng/u);
  assert.equal([...xml.matchAll(/<c:showVal val="0"\/>/gu)].length, 2);
  parts[part] = strToU8(
    xml.replace(
      "</c:ser><c:firstSliceAng",
      '</c:ser><c:dLbls><c:showVal val="1"/><c:showLeaderLines val="1"/></c:dLbls><c:firstSliceAng',
    ),
  );
  const original = zipSync(parts);
  assert.deepEqual((await validatePptx(original)).errors, []);
  const imported = await importPptx(original);
  const group = chartAt(imported.document, 0).props.groups[0];
  assert.equal(group?.kind, "doughnut");
  const [visible, hidden] = group.series;
  const label = visible?.points?.[0]?.dataLabels;
  assert.ok(label);
  assert.equal(label.text, "Sample");
  assert.equal(group.dataLabels && group.dataLabels.leaderLines, true);
  assert.equal(
    visible?.dataLabels && visible.dataLabels.leaderLines,
    undefined,
  );
  assert.equal(hidden?.dataLabels && hidden.dataLabels.leaderLines, false);
  const rebuilt = await emit(await resolveDocument(imported.document));
  const validated = await validatePptx(rebuilt.pptx);
  assert.deepEqual(validated.errors, []);
  const series = validated.slides[0]?.objects[0]?.chart?.seriesDataLabels;
  assert.ok(series?.[0]?.dataLabels);
  assert.ok(series[1]?.dataLabels);
  assert.equal(series[0].dataLabels.leaderLines, true);
  assert.equal(series[1].dataLabels.leaderLines, undefined);
});

it("validates the font slots in rich chart point-label runs and paragraph endings", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    themeOverride: { fonts: { major: "Arial", minor: "Calibri" } },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["First"] },
        series: [
          {
            name: "Series",
            values: [1],
            points: {
              0: {
                dataLabels: {
                  text: "custom",
                  style: { fontFamily: "minor" },
                },
              },
            },
          },
        ],
      },
    ],
  });
  assert.deepEqual((await validatePptx(pptx)).errors, []);
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const xml = strFromU8(parts[part]!);
  for (const tag of ["rPr", "endParaRPr"]) {
    const target = new RegExp(
      `(<a:${tag}\\b[^>]*>[^]*?<a:latin typeface="\\+mn-lt"[^]*?<a:cs typeface=")\\+mn-cs`,
      "u",
    );
    assert.match(xml, target);
    parts[part] = strToU8(xml.replace(target, "$1+mj-cs"));
    const invalid = await validatePptx(zipSync(parts));
    assert.deepEqual(
      invalid.errors.map(({ code, part }) => [code, part]),
      [["mismatched-font-slots", part]],
      tag,
    );
  }
});

it("imports paragraphs, soft breaks, and cached strings as custom point text", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "column",
        data: { kind: "shared-categories", categories: ["First", "Second"] },
        series: [
          {
            name: "Series",
            values: [1, 7],
            points: {
              0: { dataLabels: { value: true } },
              1: { dataLabels: { value: true } },
            },
          },
        ],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const rich =
    '<c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1" lang="fr-FR"/><a:t>Première</a:t></a:r><a:br/><a:r><a:rPr i="1"/><a:t>deuxième</a:t></a:r></a:p><a:p><a:r><a:rPr b="1" lang="fr-FR"/><a:t>Troisième</a:t></a:r></a:p></c:rich>';
  const cached =
    '<c:strRef><c:f>Sheet1!$A$2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Cached &amp; editable</c:v></c:pt></c:strCache></c:strRef>';
  files[part] = strToU8(
    strFromU8(files[part]!).replace(
      /<c:dLbl><c:idx val="([01])"\/>/gu,
      (head, index: string) =>
        `${head}<c:tx>${index === "0" ? rich : cached}</c:tx>`,
    ),
  );
  const imported = await importPptx(zipSync(files));
  const points = seriesOf(chartAt(imported.document, 0).props.groups[0])[0]
    ?.points;
  assert.ok(points?.[0]?.dataLabels);
  assert.equal(points[0].dataLabels.text, "Première\ndeuxième\nTroisième");
  assert.equal(points[0].dataLabels.style?.fontWeight, "bold");
  assert.equal(points[0].dataLabels.style?.lang, "fr-FR");
  assert.ok(points[1]?.dataLabels);
  assert.equal(points[1].dataLabels.text, "Cached & editable");
  const diagnostics = imported.report.diagnostics.filter(
    ({ location }) => location.part === part,
  );
  assert.equal(diagnostics.length, 1);
  const [mixedStyle] = diagnostics;
  assert.equal(mixedStyle?.code, "compatibility-fallback");
  assert.equal(mixedStyle.loss.lost, "native-mechanism");
  assert.match(mixedStyle.location.xpath ?? "", /c:dLbl\[1\]\/c:tx\/c:rich$/u);
});

it("renders custom text on separate lines and suppresses automatic fields in each chart class", async () => {
  const point = {
    dataLabels: { text: "A\nB", style: { color: "#C01957" as const } },
  };
  const points = { 0: point };
  const data = {
    kind: "shared-categories",
    categories: ["First", "Second"],
  } as const;
  const groups = [
    {
      kind: "column",
      data,
      dataLabels: { value: true },
      series: [{ name: "Series", values: [1, 7], points }],
    },
    {
      kind: "pie",
      data,
      dataLabels: { percent: true },
      series: [{ name: "Series", values: [1, 7], points }],
    },
    {
      kind: "doughnut",
      data,
      dataLabels: { category: true },
      series: [{ name: "Series", values: [1, 7], points }],
    },
    {
      kind: "scatter",
      data: { kind: "xy" },
      dataLabels: { xValue: true },
      series: [{ name: "Series", x: [1, 7], y: [1, 3], points }],
    },
  ] as const;
  const doc = deck({ width: 640, height: 360 });
  for (const group of groups) {
    doc.append(
      slide({ id: group.kind }).append(
        chart({
          style: { width: 600, height: 320, fontFamily: jostFont },
          groups: [group],
        }),
      ),
    );
  }
  const resolution = await resolveDocument(doc);
  const painted = await paint(resolution);
  assert.equal(painted.pages.length, groups.length);
  for (const page of painted.pages) {
    assert.deepEqual(page.errors, []);
    const glyphs = [
      ...(page.svg ?? "").matchAll(
        /<path [^>]+fill="#c01957"[^>]+translate\([^ ]+ ([^)]+)\)/giu,
      ),
    ];
    assert.equal(glyphs.length, 2, page.id);
    assert.ok(Number(glyphs[1]?.[1]) > Number(glyphs[0]?.[1]), page.id);
  }

  const pptx = (await emit(resolution)).pptx;
  assert.deepEqual((await validatePptx(pptx)).errors, []);
  const imported = await importPptx(pptx);
  for (const [index, originalGroup] of groups.entries()) {
    const group = chartAt(imported.document, index).props.groups[0];
    assert.equal(group?.kind, originalGroup.kind);
    const label = group.series[0]?.points?.[0]?.dataLabels;
    assert.ok(label);
    assert.equal(label.text, "A\nB");
  }
});

it("rejects empty or invalid XML point text and rejects group and series text", async () => {
  const data = {
    kind: "shared-categories",
    categories: ["First", "Second"],
  } as const;
  const series = { name: "Series", values: [1, 7] };
  const scatter = { name: "Series", x: [1, 7], y: [1, 3] };
  const textAtWrongLevel = { value: true, text: "Only at points" };
  const cases: readonly (readonly [
    ChartProps["groups"][number],
    string,
    string,
  ])[] = [
    [
      {
        kind: "column",
        data,
        series: [{ ...series, points: { 0: { dataLabels: { text: "" } } } }],
      },
      "invalid-prop",
      "groups.0.series.0.points.0.dataLabels.text",
    ],
    [
      {
        kind: "pie",
        data,
        series: [
          { ...series, points: { 0: { dataLabels: { text: "Label\u0001" } } } },
        ],
      },
      "invalid-prop",
      "groups.0.series.0.points.0.dataLabels.text",
    ],
    [
      {
        kind: "column",
        data,
        series: [{ ...series, dataLabels: { separator: "\u0001" } }],
      },
      "invalid-prop",
      "groups.0.series.0.dataLabels.separator",
    ],
    [
      { kind: "column", data, dataLabels: textAtWrongLevel, series: [series] },
      "unknown-prop",
      "groups.0.dataLabels.text",
    ],
    [
      {
        kind: "doughnut",
        data,
        series: [{ ...series, dataLabels: textAtWrongLevel }],
      },
      "unknown-prop",
      "groups.0.series.0.dataLabels.text",
    ],
    [
      {
        kind: "scatter",
        data: { kind: "xy" },
        series: [{ ...scatter, dataLabels: textAtWrongLevel }],
      },
      "unknown-prop",
      "groups.0.series.0.dataLabels.text",
    ],
  ];
  for (const [group, code, field] of cases) {
    await assert.rejects(
      buildChartDeck({
        id: "bad-label",
        style: { width: 600, height: 320 },
        groups: [group],
      }),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        const diag = error.diagnostics[0];
        assert.ok(diag && "field" in diag);
        assert.deepEqual(
          [diag.code, diag.path, diag.field],
          [code, "deck/slide[s1]/chart[bad-label]", field],
        );
        assert.ok(!("reason" in diag));
        return true;
      },
    );
  }
});

it("claims the glyphs used by a custom point label without automatic fields", async () => {
  const doc = deck({ width: 640, height: 360 }).append(
    slide({ id: "custom-glyphs" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        groups: [
          {
            kind: "column",
            data: {
              kind: "shared-categories",
              categories: ["First", "Second"],
            },
            series: [
              {
                name: "Series",
                values: [1, 7],
                points: {
                  0: {
                    dataLabels: { text: "字", style: { fontWeight: "bold" } },
                  },
                },
              },
            ],
          },
        ],
      }),
    ),
  );
  const resolution = await resolveDocument(doc);
  assert.ok(
    resolution.report.fonts.some(
      (usage) =>
        usage.family === "Jost*" &&
        usage.weight === 700 &&
        usage.missingGlyphs?.includes("字"),
    ),
  );
  await assert.rejects(
    emit(resolution, { embedFonts: "subset" }),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics.some(({ code }) => code === "font-missing-glyph"),
  );
});

it("reports native manual offsets on individual point labels and rebuilds their remaining settings", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    plotArea: { layout: { left: 20, top: 20, width: 250, height: 250 } },
    groups: [
      {
        kind: "pie",
        data: {
          kind: "shared-categories",
          categories: ["First", "Second", "Third"],
        },
        series: [
          {
            name: "Series",
            values: [1, 7, 3],
            points: {
              0: { dataLabels: { value: true, style: { color: "#C01957" } } },
              1: { dataLabels: { percent: true } },
              2: { dataLabels: { seriesName: true } },
            },
          },
        ],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  files[part] = strToU8(
    strFromU8(files[part]!).replace(
      /<c:dLbl><c:idx val="([012])"\/>/gu,
      (head, index: string) => {
        const offsets = [
          '<c:manualLayout><c:x val="0.1"/><c:y val="-0.2"/></c:manualLayout>',
          "",
          "<c:manualLayout/>",
        ];
        return `${head}<c:layout>${offsets[Number(index)]}</c:layout>`;
      },
    ),
  );

  const imported = await importPptx(zipSync(files));
  const diagnostics = imported.report.diagnostics.filter(
    ({ location }) => location.part === part,
  );
  assert.equal(diagnostics.length, 1, JSON.stringify(diagnostics));
  const [offset] = diagnostics;
  assert.equal(offset?.code, "unsupported-mechanism");
  assert.equal(offset.category, "unsupported");
  assert.equal(offset.disposition, "omitted");
  assert.equal(offset.localName, "manualLayout");
  assert.equal(offset.mechanismHint, "manualLayout");
  assert.match(
    offset.location.xpath ?? "",
    /c:dLbl\[1\]\/c:layout\/c:manualLayout$/u,
  );

  const { props } = chartAt(imported.document, 0);
  assert.ok(props.plotArea?.layout);
  assert.ok(Math.abs(props.plotArea.layout.width - 250) < 0.001);
  const group = props.groups[0];
  assert.equal(group?.kind, "pie");
  const series = group.series[0];
  assert.deepEqual(series?.values, [1, 7, 3]);
  assert.ok(series.points?.[0]?.dataLabels);
  assert.equal(series.points[0].dataLabels.value, true);
  assert.equal(series.points[0].dataLabels.style?.color, "#C01957");
  assert.ok(series.points[1]?.dataLabels);
  assert.equal(series.points[1].dataLabels.percent, true);
  assert.ok(series.points[2]?.dataLabels);
  assert.equal(series.points[2].dataLabels.seriesName, true);

  const rebuilt = await emit(await resolveDocument(imported.document));
  assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
  const reimported = await importPptx(rebuilt.pptx);
  assert.deepEqual(reimported.report.diagnostics, []);
  assert.deepEqual(chartAt(reimported.document, 0).props.groups, props.groups);
});

it("imports omitted delete values as true at each data label level", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A", "B"] },
        series: [{ name: "Sales", values: [1, 2] }],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(files[part]!);
  for (const deletion of ['<c:delete val="1"/>', "<c:delete/>"]) {
    for (const [group, series, level] of [
      [deletion, "", "group"],
      ['<c:showVal val="1"/>', deletion, "series"],
      [
        "",
        '<c:dLbl><c:idx val="0"/>' +
          deletion +
          '<c:layout><c:manualLayout><c:x val="0.1"/></c:manualLayout></c:layout></c:dLbl><c:showVal val="1"/>',
        "point",
      ],
    ] as const) {
      const xml = original
        .replace(
          "<c:cat>",
          (series && `<c:dLbls>${series}</c:dLbls>`) + "<c:cat>",
        )
        .replace(
          "</c:ser>",
          "</c:ser>" + (group && `<c:dLbls>${group}</c:dLbls>`),
        );
      const imported = await importPptx(
        zipSync({ ...files, [part]: strToU8(xml) }),
      );
      assert.deepEqual(imported.report.diagnostics, []);
      const settings = chartAt(imported.document, 0).props.groups[0]!;
      const data = seriesOf(settings)[0]!;
      assert.equal(
        level === "group"
          ? settings.dataLabels
          : level === "series"
            ? data.dataLabels
            : data.points?.[0]?.dataLabels,
        false,
        level,
      );
    }
  }
});

it("reports extended point label layouts without discarding sibling label flags", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: {
          kind: "shared-categories",
          categories: ["First", "Second", "Third", "Fourth"],
        },
        series: [
          {
            name: "Series",
            values: [1, 7, 3, 9],
            points: {
              0: { dataLabels: { value: true } },
              1: { dataLabels: { percent: true } },
              2: { dataLabels: false },
              3: { dataLabels: { value: true } },
            },
          },
        ],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const extension =
    '<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:layout><c:manualLayout><c:w val="0.3"/><c:h val="0.4"/></c:manualLayout></c15:layout><c15:showDataLabelsRange val="1"/></c:ext></c:extLst>';
  files[part] = strToU8(
    strFromU8(files[part]!)
      .replace(
        '<c:idx val="1"/>',
        '<c:idx val="1"/>' +
          extension.replace(
            /<c:manualLayout>[\s\S]*?<\/c:manualLayout>/u,
            "<c:manualLayout/>",
          ),
      )
      .replace(
        '<c:idx val="2"/>',
        '<c:idx val="2"/><c:layout><c:manualLayout><c:x val="0.5"/></c:manualLayout></c:layout>' +
          extension +
          '<c:tx><c:rich><a:p><a:fld type="VALUE"><a:t>ignored</a:t></a:fld></a:p></c:rich></c:tx>',
      )
      .replace(
        '<c:idx val="3"/>',
        '<c:idx val="3"/><c:layout><c:manualLayout custom="1"/></c:layout>',
      )
      .replace(
        /(<c:dLbl><c:idx val="0"\/>[\s\S]*?)<\/c:dLbl>/u,
        `$1${extension}</c:dLbl>`,
      ),
  );

  const imported = await importPptx(zipSync(files));
  const diagnostics = imported.report.diagnostics.filter(
    ({ location }) => location.part === part,
  );
  assert.equal(diagnostics.length, 2, JSON.stringify(diagnostics));
  const [offset, attributeOnly] = diagnostics;
  assert.equal(attributeOnly?.code, "unsupported-mechanism");
  assert.equal(attributeOnly.localName, "manualLayout");
  assert.match(
    attributeOnly.location.xpath ?? "",
    /c:dLbl\[4\]\/c:layout\/c:manualLayout$/u,
  );
  assert.equal(offset?.code, "unsupported-mechanism");
  assert.equal(offset.category, "unsupported");
  assert.equal(offset.disposition, "omitted");
  assert.equal(offset.localName, "manualLayout");
  assert.equal(offset.mechanismHint, "manualLayout");
  assert.equal(
    offset.namespaceUri,
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
  );
  assert.match(
    offset.location.xpath ?? "",
    /c:dLbl\[1\]\/c:extLst\/c:ext\/\{.*\}layout\/c:manualLayout$/u,
  );

  const group = chartAt(imported.document, 0).props.groups[0];
  assert.equal(group?.kind, "pie");
  const series = group.series[0];
  assert.ok(series?.points?.[0]?.dataLabels);
  assert.equal(series.points[0].dataLabels.value, true);
  assert.equal(series.points[0].dataLabels.category, true);
  assert.ok(series.points[1]?.dataLabels);
  assert.equal(series.points[1].dataLabels.percent, true);
  assert.equal(series.points[2]?.dataLabels, false);
  assert.ok(series.points[3]?.dataLabels);
  assert.equal(series.points[3].dataLabels.value, true);

  files[part] = strToU8(
    strFromU8(files[part]!).replace(
      /(<\/c:dLbl>)(?:(?!<c:dLbl>)[\s\S])*?<\/c:dLbls>/u,
      '$1<c:delete val="1"/></c:dLbls>',
    ),
  );
  const disabled = await importPptx(zipSync(files));
  const disabledSeries = seriesOf(
    chartAt(disabled.document, 0).props.groups[0],
  )[0];
  assert.equal(disabledSeries?.dataLabels, false);
  assert.ok(disabledSeries?.points?.[0]?.dataLabels);
  assert.equal(disabledSeries.points[0].dataLabels.value, true);
  assert.equal(disabledSeries.points[2]?.dataLabels, false);
});

it("expands native fields in custom sample-size annotations from the chart data", async () => {
  const pptx = await buildChartDeck(
    {
      style: { width: 600, height: 320, fontFamily: jostFont },
      groups: [
        {
          kind: "pie",
          data: { kind: "shared-categories", categories: ["Alive", "Dead"] },
          series: [
            {
              name: "Percent",
              values: [88.799898296465798, 11.200101703534198],
              points: {
                0: {
                  dataLabels: {
                    category: true,
                    value: true,
                    numberFormat: '#"%"',
                    style: { color: "#C01957" },
                  },
                },
                1: {
                  dataLabels: {
                    category: true,
                    value: true,
                    numberFormat: '#"%"',
                    style: { color: "#C01957" },
                  },
                },
              },
            },
          ],
        },
      ],
    },
    { embedFonts: "full" },
  );
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  files[part] = strToU8(
    strFromU8(files[part]!).replace(
      /<c:dLbl><c:idx val="([01])"\/>/gu,
      (head, index: string) =>
        `${head}<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{30CB9EAC-FD4D-4142-A0DD-E3F806906752}" type="CATEGORYNAME"><a:t>[CATEGORY NAME]</a:t></a:fld><a:r><a:t>, </a:t></a:r><a:fld id="{B4F8C2A1-661A-4635-BBC1-1BA045B36299}" type="VALUE"><a:t>[VALUE]</a:t></a:fld><a:r><a:t> (N=${index === "0" ? "6,985" : "881"})</a:t></a:r></a:p></c:rich></c:tx>`,
    ),
  );
  const imported = await importPptx(zipSync(files));
  const points = seriesOf(chartAt(imported.document, 0).props.groups[0])[0]
    ?.points;
  const expected = ["Alive, 89% (N=6,985)", "Dead, 11% (N=881)"];
  for (const [index, text] of expected.entries()) {
    const label = points?.[index]?.dataLabels;
    assert.ok(label);
    assert.equal(label.text, text);
  }
  const fallbacks = imported.report.diagnostics.filter(
    ({ location }) => location.part === part,
  );
  assert.equal(fallbacks.length, 2);
  for (const [index, diagnostic] of fallbacks.entries()) {
    assert.equal(diagnostic.code, "compatibility-fallback");
    assert.equal(diagnostic.loss.lost, "native-mechanism");
    assert.ok(
      diagnostic.location.xpath?.endsWith(`/c:dLbl[${index + 1}]/c:tx/c:rich`),
    );
  }
  const resolution = await resolveDocument(imported.document);
  const painted = await paint(resolution);
  assert.deepEqual(painted.pages[0]?.errors, []);
  const glyphs = painted.pages[0]?.svg?.match(/<path [^>]+fill="#c01957"/giu);
  assert.equal(glyphs?.length, expected.join("").replaceAll(" ", "").length);
  const generated = createCodegen(documentCapabilities);
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "dynamic-point-label",
      originLabel: "roundtrip-imported",
      result: generated(imported.document, { target }),
      assertRebuilt: (_validation, rebuiltPptx) => {
        const rebuilt = strFromU8(unzipSync(rebuiltPptx)[part]!);
        for (const text of expected)
          assert.ok(rebuilt.includes(`<a:t>${text}</a:t>`));
      },
    })),
    ["dynamic-point-label"],
    "roundtrip-imported",
  );
});

it("drops only automatic field templates with the effective order, flags, and separator", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: {
          kind: "shared-categories",
          categories: ["A", "B", "C", "D", "E"],
        },
        series: [
          {
            name: "Series",
            values: [1, 2, 3, 4, 5],
            points: {
              0: { dataLabels: { value: true, position: "center" } },
              1: { dataLabels: { value: true, position: "center" } },
              2: { dataLabels: { value: true, position: "center" } },
              3: { dataLabels: { value: true, position: "center" } },
              4: { dataLabels: { value: true, position: "center" } },
            },
          },
        ],
      },
    ],
  });
  const field = (type: string) =>
    `<a:fld id="{30CB9EAC-FD4D-4142-A0DD-E3F806906752}" type="${type}"><a:t>[cached]</a:t></a:fld>`;
  const sep = "<a:r><a:t> | </a:t></a:r>";
  const series = field("SERIESNAME");
  const category = field("CATEGORYNAME");
  const value = field("VALUE");
  const inlines = [
    [series, sep, category, sep, value],
    [value, sep, category, sep, series],
    [series, "<a:r><a:t>, </a:t></a:r>", category, sep, value],
    [series, sep, value],
    [series, sep, category, sep, value],
  ];
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  files[part] = strToU8(
    strFromU8(files[part]!)
      .replace(/<c:show(?:Val|CatName|SerName) val="[01]"\/>/gu, "")
      .replace(
        "</c:ser>",
        '</c:ser><c:dLbls><c:showVal/><c:showCatName val="1"/><c:showSerName val="1"/><c:separator> | </c:separator></c:dLbls>',
      )
      .replace(
        /(<c:dLbl><c:idx val="([0-4])"\/>)([\s\S]*?)(<\/c:dLbl>)/gu,
        (_match, head: string, index: string, settings: string, end: string) =>
          `${head}<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>${inlines[Number(index)]?.join("")}</a:p></c:rich></c:tx>${settings}${Number(index) >= 3 ? '<c:showCatName val="0"/>' : ""}${end}`,
      ),
  );
  const imported = await importPptx(zipSync(files));
  const group = chartAt(imported.document, 0).props.groups[0]!;
  assert.equal(group.kind, "pie");
  assert.ok(group.dataLabels);
  assert.equal(group.dataLabels.value, true);
  assert.equal(group.dataLabels.category, true);
  assert.equal(group.dataLabels.seriesName, true);
  assert.equal(group.dataLabels.separator, " | ");
  const expected = [
    undefined,
    "2 | B | Series",
    "Series, C | 3",
    undefined,
    "Series | E | 5",
  ];
  for (const [index, text] of expected.entries()) {
    const label: false | ChartDataLabelOverride | undefined =
      group.series[0]?.points?.[index]?.dataLabels;
    assert.ok(label);
    assert.equal(label.text, text);
    assert.equal(label.category, index === 3 ? false : undefined);
  }
  const diagnostics = imported.report.diagnostics.filter(
    ({ location }) => location.part === part,
  );
  assert.equal(diagnostics.length, 3);
  for (const [diagnostic, index] of diagnostics.map(
    (entry, index) => [entry, [2, 3, 5][index]] as const,
  )) {
    assert.equal(diagnostic.code, "compatibility-fallback");
    assert.equal(diagnostic.loss.lost, "native-mechanism");
    assert.ok(
      diagnostic.location.xpath?.endsWith(`/c:dLbl[${index}]/c:tx/c:rich`),
    );
  }
  const generate = createCodegen(documentCapabilities);
  for (const target of ["vanilla", "react"] as const) {
    const generated = generate(imported.document, { target });
    assert.ok(
      Object.values(generated.files).some(
        (content) =>
          typeof content === "string" && content.includes("Series, C | 3"),
      ),
    );
    assert.ok(
      Object.values(generated.files).every(
        (content) =>
          typeof content !== "string" ||
          (!content.includes("[cached]") &&
            !content.includes("Series | A | 1") &&
            !content.includes("Series | 4")),
      ),
    );
  }
});

it("expands scatter X and Y coordinates, cell range caches, and pie percentages independently", async () => {
  const cases = [
    {
      group: {
        kind: "scatter",
        data: { kind: "xy" },
        series: [
          {
            name: "Measurements",
            x: [2.5, 3.4],
            y: [8.6, 9.7],
            points: {
              1: {
                dataLabels: { value: true, xValue: true, numberFormat: "0.00" },
              },
            },
          },
        ],
      },
      paragraphs: [["SERIESNAME", "XVALUE", "YVALUE"], ["CELLRANGE"]],
      extension:
        '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange><c15:f>Sheet1!$D$2:$D$3</c15:f><c15:dlblRangeCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Other sample</c:v></c:pt><c:pt idx="1"><c:v>Second sample</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>',
      expected: "Measurements\n3.40\n9.70\nSecond sample!",
    },
    {
      group: {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["First", "Second"] },
        series: [
          {
            name: "Distribution",
            values: [1, 3],
            points: { 1: { dataLabels: { percent: true } } },
          },
        ],
      },
      paragraphs: [["CATEGORYNAME", "PERCENTAGE"], ["VALUE"]],
      extension: "",
      expected: "Second\n75%\n3!",
    },
  ] satisfies readonly {
    readonly group: ChartProps["groups"][number];
    readonly paragraphs: readonly (readonly string[])[];
    readonly extension: string;
    readonly expected: string;
  }[];
  for (const { group, paragraphs, extension, expected } of cases) {
    const pptx = await buildChartDeck({
      style: { width: 600, height: 320 },
      groups: [group],
    });
    const files = unzipSync(pptx);
    const part = "ppt/charts/chart1.xml";
    const label = paragraphs
      .map(
        (fields, index) =>
          `<a:p>${fields.map((type) => `<a:fld id="{30CB9EAC-FD4D-4142-A0DD-E3F806906752}" type="${type}"><a:t>[cached]</a:t></a:fld>`).join("<a:br/>")}${index === 1 ? "<a:r><a:t>!</a:t></a:r>" : ""}</a:p>`,
      )
      .join("");
    files[part] = strToU8(
      strFromU8(files[part]!)
        .replace(
          '<c:dLbl><c:idx val="1"/>',
          `<c:dLbl><c:idx val="1"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${label}</c:rich></c:tx>`,
        )
        .replace("</c:ser>", `${extension}</c:ser>`),
    );
    const imported = await importPptx(zipSync(files));
    const actual = seriesOf(chartAt(imported.document, 0).props.groups[0])[0]
      ?.points?.[1]?.dataLabels;
    assert.deepEqual(structuredClone(actual), {
      text: expected,
      ...(group.kind === "scatter" ? { numberFormat: "0.00" } : {}),
    });
    const diagnostics = imported.report.diagnostics.filter(
      ({ location }) => location.part === part,
    );
    assert.equal(diagnostics.length, 1);
    assert.equal(diagnostics[0]?.code, "compatibility-fallback");
    assert.equal(diagnostics[0]?.loss.lost, "native-mechanism");
  }
});

it("cascades chart point text-body list decorations before paragraph and run styles", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A"] },
        series: [{ name: "S", values: [1] }],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(files[part]!);
  const parent =
    '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr u="sng"/></a:pPr></a:p></c:txPr>';
  const levels =
    '<a:lstStyle><a:defPPr><a:defRPr u="sng"/></a:defPPr><a:lvl2pPr><a:defRPr u="none"/></a:lvl2pPr></a:lstStyle>';
  const pPr = '<a:pPr lvl="1"/>';
  const run = "<a:r><a:t>Label</a:t></a:r>";
  for (const target of ["rich", "txPr"]) {
    const rich = `<c:tx><c:rich><a:bodyPr/>${target === "rich" ? levels : ""}<a:p>${pPr}${run}</a:p></c:rich></c:tx>`;
    const props =
      target === "txPr"
        ? `<c:txPr><a:bodyPr/>${levels}<a:p>${pPr}</a:p></c:txPr>`
        : "";
    const series = `<c:dLbls><c:dLbl><c:idx val="0"/>${rich}${props}</c:dLbl>${parent}<c:showPercent val="1"/></c:dLbls>`;
    const xml = original.replace("<c:cat>", series + "<c:cat>");
    let bytes: Uint8Array = zipSync({ ...files, [part]: strToU8(xml) });
    for (let pass = 0; pass < 2; pass++) {
      const imported = await importPptx(bytes);
      const point = seriesOf(chartAt(imported.document, 0).props.groups[0])[0]!
        .points?.[0]?.dataLabels;
      assert.ok(point);
      assert.equal(point.style?.textDecoration, "none", target);
      bytes = (await emit(await resolveDocument(imported.document))).pptx;
    }
  }
});

it("reports malformed chart shadow attributes and preserves native shadow colors", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "pie",
        data: { kind: "shared-categories", categories: ["A"] },
        series: [
          {
            name: "S",
            values: [1],
            dataLabels: {
              value: true,
              style: { textShadow: { color: "#112233", blur: 1 } },
            },
          },
        ],
      },
    ],
  });
  const parts = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[part]!);
  const systemColor = '<a:sysClr val="windowText" lastClr="FF0000"/>';
  const offsetColor =
    '<a:schemeClr val="accent1"><a:lumOff val="25000"/></a:schemeClr>';
  for (const [attrs, invalid, color, expectedColor] of [
    ['blurRad="-1" dist="-1"', ["blurRad", "dist"], systemColor, undefined],
    ['dir="21600000"', ["dir"], systemColor, undefined],
    ['blurRad="9525"', undefined, systemColor, "#FF0000"],
    [
      'blurRad="9525"',
      undefined,
      offsetColor,
      { slot: "accent1", lumMod: 1, lumOff: 0.25 },
    ],
  ] as const) {
    const xml = original.replace(
      /<a:outerShdw\b[^>]*>[\s\S]*?<\/a:outerShdw>/u,
      `<a:outerShdw ${attrs}>${color}</a:outerShdw>`,
    );
    assert.notEqual(xml, original);
    const imported = await importPptx(
      zipSync({ ...parts, [part]: strToU8(xml) }),
    );
    const labels = seriesOf(chartAt(imported.document, 0).props.groups[0])[0]!
      .dataLabels;
    assert.ok(labels);
    if (invalid !== undefined) {
      assert.equal(labels.style?.textShadow, undefined);
      assert.deepEqual(
        imported.report.diagnostics.map((issue) => [
          issue.code,
          issue.location.xpath?.split("/").at(-1),
        ]),
        invalid.map((name) => ["invalid-xml-value", `@${name}`]),
      );
    } else {
      assert.deepEqual(structuredClone(labels.style?.textShadow), {
        color: expectedColor,
        blur: 1,
      });
      assert.deepEqual(imported.report.diagnostics, []);
    }
  }
});

it("evaluates shared point-label runs and fields with each series' data and label style", async () => {
  const pptx = await buildChartDeck({
    style: { width: 600, height: 320 },
    groups: [
      {
        kind: "column",
        data: { kind: "shared-categories", categories: ["One", "Two"] },
        series: [
          {
            name: "Red",
            values: [3, 4],
            dataLabels: {
              value: true,
              style: {
                color: "#C01957",
                textShadow: { color: "#888888", distance: 2 },
              },
            },
          },
          {
            name: "Blue",
            values: [7, 8],
            dataLabels: {
              value: true,
              style: {
                color: "#134AAB",
                textShadow: { color: "#888888", distance: 2 },
              },
            },
          },
        ],
      },
    ],
  });
  const files = unzipSync(pptx);
  const part = "ppt/charts/chart1.xml";
  const red = '<a:solidFill><a:srgbClr val="C01957"/></a:solidFill>';
  const field =
    '<a:fld type="VALUE"><a:rPr><a:effectLst><a:glow rad="1000"/></a:effectLst></a:rPr><a:t>cached</a:t></a:fld>';
  const rich = (index: number, runs: string) =>
    `<c:dLbl><c:idx val="${index}"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></c:rich></c:tx></c:dLbl>`;
  const text = (value: string, fill = "") =>
    `<a:r><a:rPr>${fill}</a:rPr><a:t>${value}</a:t></a:r>`;
  const shared =
    rich(0, field + text(" items")) +
    rich(1, text("Red", red) + text(" label"));
  // The local runs match the red series' sibling txPr; the group label applies only to blue here.
  files[part] = strToU8(
    strFromU8(files[part]!)
      .replace(
        "<c:dLbls>",
        "<c:dLbls>" + rich(1, text("Local", red) + text(" label")),
      )
      .replace(
        /<\/c:ser>(?![\s\S]*<\/c:ser>)/u,
        `</c:ser><c:dLbls>${shared}</c:dLbls>`,
      ),
  );
  const imported = await importPptx(zipSync(files));
  for (const [i, series] of seriesOf(
    chartAt(imported.document, 0).props.groups[0],
  ).entries()) {
    const dynamic = series.points?.[0]?.dataLabels;
    const fixed = series.points?.[1]?.dataLabels;
    assert.ok(dynamic);
    assert.ok(fixed);
    assert.equal(dynamic.text, i === 0 ? "3 items" : "7 items");
    assert.equal(dynamic.style, undefined);
    assert.equal(fixed.text, i === 0 ? "Local label" : "Red label");
    assert.deepEqual({ ...fixed.style }, i === 0 ? {} : { color: "#C01957" });
  }
  const diagnostics = imported.report.diagnostics.filter(
    ({ location }) => location.part === part,
  );
  assert.equal(diagnostics.length, 3, JSON.stringify(diagnostics));
  assert.ok(
    diagnostics.some(
      (d) =>
        d.code === "unconsumed-xml" &&
        d.localName === "glow" &&
        d.location.xpath?.endsWith("/a:fld/a:rPr/a:effectLst/a:glow"),
    ),
  );
  assert.ok(
    diagnostics.some(
      (d) =>
        d.code === "compatibility-fallback" &&
        d.preferredMechanism === "mixed chart data label text styles" &&
        d.location.xpath?.endsWith("/c:barChart/c:dLbls/c:dLbl[2]/c:tx/c:rich"),
    ),
  );
  assert.ok(
    diagnostics.some(
      (d) =>
        d.code === "compatibility-fallback" &&
        d.preferredMechanism === "dynamic chart data label fields",
    ),
  );
  const rebuilt = await emit(await resolveDocument(imported.document));
  const xml = strFromU8(unzipSync(rebuilt.pptx)[part]!);
  for (const value of ["3 items", "7 items", "Local label", "Red label"]) {
    assert.ok(xml.includes(`<a:t>${value}</a:t>`));
  }
  const reimported = await importPptx(rebuilt.pptx);
  assert.deepEqual(reimported.report.diagnostics, []);
  for (const [index, series] of seriesOf(
    chartAt(reimported.document, 0).props.groups[0],
  ).entries()) {
    const label = series.points?.[1]?.dataLabels;
    assert.ok(label);
    assert.deepEqual(
      { ...label.style },
      index === 0 ? {} : { color: "#C01957" },
    );
  }
});

it("cascades independent underline and strike declarations through shared and local chart labels", async () => {
  const files = unzipSync(
    await buildChartDeck(
      {
        style: {
          width: 600,
          height: 320,
          fontFamily: jostFont,
          textDecoration: "underline",
        },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["A", "B", "C"] },
            series: [
              { name: "First", values: [1, 2, 3] },
              { name: "Second", values: [4, 5, 6] },
            ],
          },
        ],
      },
      { embedFonts: "full" },
    ),
  );
  const part = "ppt/charts/chart1.xml";
  const txPr = (attrs: string, color?: string) =>
    `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr ${attrs}>${color ? `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>` : ""}</a:defRPr></a:pPr></a:p></c:txPr>`;
  const point = (idx: number, runs: string, properties = "") =>
    `<c:dLbl><c:idx val="${idx}"/><c:tx><c:rich><a:bodyPr/><a:p>${runs}</a:p></c:rich></c:tx>${properties}</c:dLbl>`;
  const shared =
    point(
      0,
      '<a:fld type="VALUE"><a:rPr u="none"/><a:t>cached</a:t></a:fld>',
      txPr("", "FC0152"),
    ) +
    point(
      1,
      "<a:r><a:t>Static</a:t></a:r>",
      txPr('strike="noStrike"', "27A39B"),
    ) +
    point(
      2,
      '<a:r><a:rPr strike="sngStrike"/><a:t>Double</a:t></a:r>',
      txPr('u="sng"', "DC7123"),
    );
  let seriesIndex = 0;
  files[part] = strToU8(
    strFromU8(files[part]!)
      .replaceAll("<c:cat>", () => {
        const local =
          seriesIndex++ === 0
            ? point(1, "<a:r><a:t>Local</a:t></a:r>") +
              txPr('strike="noStrike"')
            : txPr('u="none"');
        return `<c:dLbls>${local}</c:dLbls><c:cat>`;
      })
      .replace(
        /<\/c:ser>(?![\s\S]*<\/c:ser>)/u,
        `</c:ser><c:dLbls>${shared}${txPr('strike="sngStrike"')}<c:showVal val="1"/></c:dLbls>`,
      ),
  );
  const imported = await importPptx(zipSync(files));
  const expected = [
    [
      { style: { color: "#FC0152", textDecoration: "none" } },
      { text: "Local", style: { color: "#27A39B" } },
      { text: "Double", style: { color: "#DC7123" } },
    ],
    [
      { style: { color: "#FC0152" } },
      { text: "Static", style: { color: "#27A39B", textDecoration: "none" } },
      {
        text: "Double",
        style: { color: "#DC7123", textDecoration: "underline" },
      },
    ],
  ];
  function checkLabels(document: CommonNode) {
    const { props } = chartAt(document, 0);
    assert.equal(props.style?.textDecoration, "underline");
    const group = props.groups[0]!;
    assert.equal((group.dataLabels || undefined)?.style, undefined);
    for (const [idx, series] of seriesOf(group).entries()) {
      assert.equal(
        (series.dataLabels || undefined)?.style?.textDecoration,
        idx === 0 ? undefined : "line-through",
      );
      assert.deepEqual(
        [0, 1, 2].map((i) => structuredClone(series.points?.[i]?.dataLabels)),
        expected[idx],
      );
    }
  }
  const groupLabels = chartAt(imported.document, 0).props.groups[0]?.dataLabels;
  assert.ok(groupLabels && groupLabels.value);
  checkLabels(imported.document);
  const losses = imported.report.diagnostics.filter(
    (d) => d.location.part === part,
  );
  assert.equal(losses.length, 1, JSON.stringify(losses));
  const [loss] = losses;
  assert.equal(loss?.code, "compatibility-fallback");
  assert.equal(loss.preferredMechanism, "underline-and-strike");
  assert.equal(loss.selectedFallback, "underline");
  assert.ok(loss.location.xpath?.endsWith("/c:dLbl[3]/c:tx/c:rich/a:p/a:r"));

  const resolution = await resolveDocument(imported.document);
  const [page] = (await paint(resolution)).pages;
  assert.deepEqual(page?.errors, []);
  for (const [color, count] of [
    ["FC0152", 1],
    ["27A39B", 1],
    ["DC7123", 2],
  ] as const)
    assert.equal(
      page?.svg?.match(new RegExp(`<rect[^>]*fill="#${color}"`, "giu"))?.length,
      count,
    );
  async function checkPptx(bytes: Uint8Array) {
    const xml = strFromU8(unzipSync(bytes)[part]!);
    const pointAttrs = [...xml.matchAll(/<c:dLbl>([\s\S]*?)<\/c:dLbl>/gu)].map(
      (m) => m[1]!.match(/<c:txPr>[\s\S]*?<a:defRPr ([^>]+)/u)?.[1],
    );
    assert.equal(pointAttrs.length, 6);
    for (const [idx, attrs] of pointAttrs.entries()) {
      assert.ok(attrs);
      const decoration = [
        "none",
        "underline",
        "underline",
        "line-through",
        "none",
        "underline",
      ][idx];
      assert.ok(
        attrs.includes(decoration === "underline" ? 'u="sng"' : 'u="none"'),
        attrs,
      );
      assert.ok(
        attrs.includes(
          decoration === "line-through"
            ? 'strike="sngStrike"'
            : 'strike="noStrike"',
        ),
        attrs,
      );
    }
    const again = await importPptx(bytes);
    assert.deepEqual(again.report.diagnostics, []);
    checkLabels(again.document);
  }
  await checkPptx((await emit(resolution)).pptx);
  const generate = createCodegen(documentCapabilities);
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "chart-label-decorations",
      originLabel: "roundtrip-imported",
      result: generate(imported.document, { target }),
      assertRebuilt: (_validation, bytes) => checkPptx(bytes),
    })),
    ["chart-label-decorations"],
    "roundtrip-imported",
  );
});

it("imports edge-mode manualLayout boxes for title, legend, and plotArea and survives codegen and rebuild", async () => {
  const baseDeck = deck({ width: 640, height: 360 }).append(
    slide({ id: "edge-four" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        title: { text: "Edge Layout Title" },
        legend: { position: "right" },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
            series: [{ name: "Sales", values: [12, 18] }],
          },
        ],
      }),
    ),
    slide({ id: "edge-mixed" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        title: { text: "Mixed Edge Title" },
        legend: { position: "right" },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["A", "B"] },
            series: [{ name: "Volume", values: [5, 9] }],
          },
        ],
      }),
    ),
  );
  const emitted = await emit(await resolveDocument(baseDeck), {
    embedFonts: "full",
  });
  const parts = unzipSync(emitted.pptx);

  const chart1Xml = strFromU8(parts["ppt/charts/chart1.xml"]!)
    .replace(
      "<c:title>",
      '<c:title><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.1"/><c:y val="0.05"/><c:w val="0.9"/><c:h val="0.2"/></c:manualLayout></c:layout>',
    )
    .replace(
      "<c:plotArea><c:layout/>",
      '<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.15"/><c:y val="0.25"/><c:w val="0.75"/><c:h val="0.85"/></c:manualLayout></c:layout>',
    )
    .replace(
      "<c:legend>",
      '<c:legend><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.78"/><c:y val="0.25"/><c:w val="0.98"/><c:h val="0.65"/></c:manualLayout></c:layout>',
    );

  const chart2Xml = strFromU8(parts["ppt/charts/chart2.xml"]!)
    .replace(
      "<c:title>",
      '<c:title><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="factor"/><c:x val="0.1"/><c:y val="0.05"/><c:w val="0.8"/><c:h val="0.15"/></c:manualLayout></c:layout>',
    )
    .replace(
      "<c:plotArea><c:layout/>",
      '<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.1"/><c:y val="0.25"/><c:w val="1.0000005"/><c:h val="0.9"/></c:manualLayout></c:layout>',
    )
    .replace(
      "<c:legend>",
      '<c:legend><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:x val="0.75"/><c:y val="0.2"/><c:w val="0.95"/></c:manualLayout></c:layout>',
    );

  parts["ppt/charts/chart1.xml"] = strToU8(chart1Xml);
  parts["ppt/charts/chart2.xml"] = strToU8(chart2Xml);

  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(imported.report.diagnostics, []);

  function assertLayoutClose(
    actual: ChartFrameLayout | undefined,
    expected: ChartFrameLayout,
  ) {
    assert.ok(actual !== undefined);
    assert.ok(
      Math.abs(actual.left - expected.left) < 1e-6,
      `left ${actual.left} !== ${expected.left}`,
    );
    assert.ok(
      Math.abs(actual.top - expected.top) < 1e-6,
      `top ${actual.top} !== ${expected.top}`,
    );
    if (expected.width === undefined) {
      assert.equal(actual.width, undefined);
    } else {
      assert.ok(
        actual.width !== undefined &&
          Math.abs(actual.width - expected.width) < 1e-6,
        `width ${actual.width} !== ${expected.width}`,
      );
    }
    if (expected.height === undefined) {
      assert.equal(actual.height, undefined);
    } else {
      assert.ok(
        actual.height !== undefined &&
          Math.abs(actual.height - expected.height) < 1e-6,
        `height ${actual.height} !== ${expected.height}`,
      );
    }
  }

  function verifyEdgeLayouts(document: CommonNode) {
    const first = chartAt(document, 0).props;
    assert.ok(typeof first.title === "object");
    assertLayoutClose(first.title.layout, {
      left: 60,
      top: 16,
      width: 480,
      height: 48,
    });
    assertLayoutClose(first.plotArea?.layout, {
      left: 90,
      top: 80,
      width: 360,
      height: 192,
    });
    assert.ok(typeof first.legend === "object");
    assertLayoutClose(first.legend.layout, {
      left: 468,
      top: 80,
      width: 120,
      height: 128,
    });

    const second = chartAt(document, 1).props;
    assert.ok(typeof second.title === "object");
    assertLayoutClose(second.title.layout, {
      left: 60,
      top: 16,
      width: 420,
      height: 48,
    });
    assertLayoutClose(second.plotArea?.layout, {
      left: 60,
      top: 80,
      width: 540,
      height: 208,
    });
    assert.ok(typeof second.legend === "object");
    assertLayoutClose(second.legend.layout, {
      left: 450,
      top: 64,
      width: 120,
    });
  }

  verifyEdgeLayouts(imported.document);

  const resolution = await resolveDocument(imported.document);
  const painted = await paint(resolution);
  for (const page of painted.pages) {
    assert.deepEqual(page.errors, []);
  }

  const rebuilt = await emit(resolution);
  assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
  const reimported = await importPptx(rebuilt.pptx);
  assert.deepEqual(reimported.report.diagnostics, []);
  verifyEdgeLayouts(reimported.document);

  const generate = createCodegen(documentCapabilities);
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "chart-edge-manual-layout",
      originLabel: "roundtrip-imported",
      result: generate(imported.document, { target }),
      assertRebuilt: async (validation, bytes) => {
        assert.deepEqual(validation.errors, []);
        const checked = await importPptx(bytes);
        assert.deepEqual(checked.report.diagnostics, []);
        verifyEdgeLayouts(checked.document);
      },
    })),
    ["chart-edge-manual-layout"],
    "roundtrip-imported",
  );
});

it("ignores degenerate or unrecognized edge-mode manualLayout bounds and falls back to automatic layout", async () => {
  const baseDeck = deck({ width: 640, height: 360 }).append(
    slide({ id: "degenerate-1" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        title: { text: "Fallback Title" },
        legend: { position: "right" },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["A", "B"] },
            series: [{ name: "S1", values: [4, 7] }],
          },
        ],
      }),
    ),
    slide({ id: "degenerate-2" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        title: { text: "Unknown Mode Title" },
        legend: { position: "bottom" },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["C", "D"] },
            series: [{ name: "S2", values: [6, 3] }],
          },
        ],
      }),
    ),
  );
  const emitted = await emit(await resolveDocument(baseDeck), {
    embedFonts: "full",
  });
  const parts = unzipSync(emitted.pptx);

  parts["ppt/charts/chart1.xml"] = strToU8(
    strFromU8(parts["ppt/charts/chart1.xml"]!)
      .replace(
        "<c:title>",
        '<c:title><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.4"/><c:y val="0.1"/><c:w val="0.2"/><c:h val="0.3"/></c:manualLayout></c:layout>',
      )
      .replace(
        "<c:plotArea><c:layout/>",
        '<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.1"/><c:y val="0.6"/><c:w val="0.8"/><c:h val="0.6"/></c:manualLayout></c:layout>',
      )
      .replace(
        "<c:legend>",
        '<c:legend><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.5"/><c:y val="0.2"/><c:w val="1.2"/><c:h val="0.7"/></c:manualLayout></c:layout>',
      ),
  );

  parts["ppt/charts/chart2.xml"] = strToU8(
    strFromU8(parts["ppt/charts/chart2.xml"]!)
      .replace(
        "<c:title>",
        '<c:title><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="unknown"/><c:x val="0.1"/><c:y val="0.1"/><c:w val="0.5"/></c:manualLayout></c:layout>',
      )
      .replace(
        "<c:plotArea><c:layout/>",
        '<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="edge"/><c:hMode val="edge"/><c:x val="0.1"/><c:y val="0.5"/><c:w val="0.8"/><c:h val="1.5"/></c:manualLayout></c:layout>',
      )
      .replace(
        "<c:legend>",
        '<c:legend><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:hMode val="invalid"/><c:x val="0.2"/><c:y val="0.7"/><c:h val="0.2"/></c:manualLayout></c:layout>',
      ),
  );

  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(imported.report.diagnostics, []);

  for (const slideIndex of [0, 1]) {
    const props = chartAt(imported.document, slideIndex).props;
    assert.equal(
      typeof props.title === "object" ? props.title.layout : undefined,
      undefined,
    );
    assert.equal(
      typeof props.legend === "object" ? props.legend.layout : undefined,
      undefined,
    );
    assert.equal(props.plotArea?.layout, undefined);
  }

  const resolution = await resolveDocument(imported.document);
  const painted = await paint(resolution);
  for (const page of painted.pages) {
    assert.deepEqual(page.errors, []);
  }
  const rebuilt = await emit(resolution);
  assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
});

it("narrows out-of-range foreign dLblPos locally on radar, ofPie, and stacked bar charts without dropping groups", async () => {
  const baseDeck = deck({ width: 640, height: 360 }).append(
    slide({ id: "radar-slide" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        groups: [
          {
            kind: "radar",
            data: { kind: "shared-categories", categories: ["A", "B", "C"] },
            series: [
              {
                name: "Score",
                values: [10, 20, 30],
                dataLabels: { value: true },
                points: { 1: { dataLabels: { text: "Peak" } } },
              },
            ],
          },
        ],
      }),
    ),
    slide({ id: "ofpie-slide" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        groups: [
          {
            kind: "pieOfPie",
            data: {
              kind: "shared-categories",
              categories: ["North", "East", "South", "West"],
            },
            dataLabels: { value: true },
            series: [
              {
                name: "Share",
                values: [40, 30, 20, 10],
                dataLabels: { value: true },
              },
            ],
            summarySlice: {
              label: "Tail",
              dataLabels: {
                position: "center",
                style: { color: "#196345" },
              },
            },
          },
        ],
      }),
    ),
    slide({ id: "stacked-slide" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        groups: [
          {
            kind: "column",
            stacking: "stacked",
            data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
            series: [
              {
                name: "Units",
                values: [12, 18],
                dataLabels: { value: true },
                points: { 0: { dataLabels: { text: "Q1_TOP" } } },
              },
            ],
          },
        ],
      }),
    ),
  );

  const emitted = await emit(await resolveDocument(baseDeck), {
    embedFonts: "subset",
  });
  const parts = unzipSync(emitted.pptx);

  parts["ppt/charts/chart1.xml"] = strToU8(
    strFromU8(parts["ppt/charts/chart1.xml"]!)
      .replace(
        /<c:dLbl>(\s*<c:idx val="1"\/>.*?)<c:showLegendKey/su,
        '<c:dLbl>$1<c:dLblPos val="ctr"/><c:showLegendKey',
      )
      .replace(
        /<\/c:dLbl><c:showLegendKey/u,
        '</c:dLbl><c:dLblPos val="ctr"/><c:showLegendKey',
      ),
  );

  parts["ppt/charts/chart2.xml"] = strToU8(
    strFromU8(parts["ppt/charts/chart2.xml"]!)
      .replace(/<c:dLblPos val="ctr"\/>/gu, '<c:dLblPos val="l"/>')
      .replace(
        /<\/c:dLbl><c:showLegendKey/u,
        '</c:dLbl><c:dLblPos val="l"/><c:showLegendKey',
      )
      .replace(
        /<c:ofPieChart>(.*?)<c:serLines/su,
        '<c:ofPieChart>$1<c:dLbls><c:dLblPos val="l"/><c:showVal val="1"/></c:dLbls><c:serLines',
      ),
  );

  parts["ppt/charts/chart3.xml"] = strToU8(
    strFromU8(parts["ppt/charts/chart3.xml"]!)
      .replace(
        /<c:dLbl>(\s*<c:idx val="0"\/>.*?)<c:showLegendKey/su,
        '<c:dLbl>$1<c:dLblPos val="outEnd"/><c:showLegendKey',
      )
      .replace(
        /<\/c:dLbl><c:showLegendKey/u,
        '</c:dLbl><c:dLblPos val="outEnd"/><c:showLegendKey',
      ),
  );

  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(
    imported.report.diagnostics.filter((d) => d.code === "corrupt-part"),
    [],
  );

  const radarGroup = chartAt(imported.document, 0).props.groups[0];
  assert.equal(radarGroup?.kind, "radar");
  const radarLabels = seriesOf(radarGroup)[0]?.dataLabels;
  assert.ok(radarLabels && typeof radarLabels === "object");
  assert.equal(radarLabels.value, true);
  assert.equal(radarLabels.position, undefined);

  const ofPieGroup = chartAt(imported.document, 1).props.groups[0];
  assert.equal(ofPieGroup?.kind, "pieOfPie");
  assert.ok(ofPieGroup.dataLabels && typeof ofPieGroup.dataLabels === "object");
  assert.equal(ofPieGroup.dataLabels.position, undefined);
  assert.equal(ofPieGroup.dataLabels.value, true);
  assert.equal(ofPieGroup.summarySlice?.label, "Tail");
  assert.ok(
    ofPieGroup.summarySlice?.dataLabels &&
      typeof ofPieGroup.summarySlice.dataLabels === "object",
  );
  assert.equal(ofPieGroup.summarySlice.dataLabels.position, undefined);
  assert.equal(ofPieGroup.summarySlice.dataLabels.style?.color, "#196345");

  const stackedGroup = chartAt(imported.document, 2).props.groups[0];
  assert.equal(stackedGroup?.kind, "column");
  const stackedLabels = seriesOf(stackedGroup)[0]?.dataLabels;
  assert.ok(stackedLabels && typeof stackedLabels === "object");
  assert.equal(stackedLabels.value, true);
  assert.equal(stackedLabels.position, undefined);

  const resolution = await resolveDocument(imported.document);
  const painted = await paint(resolution);
  for (const page of painted.pages) {
    assert.deepEqual(page.errors, []);
  }
  const rebuilt = await emit(resolution);
  assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);

  const generate = createCodegen(documentCapabilities);
  await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "chart-foreign-dlblpos-narrowing",
      originLabel: "roundtrip-imported",
      result: generate(imported.document, { target }),
      assertRebuilt: async (validation) => {
        assert.deepEqual(validation.errors, []);
      },
    })),
    ["chart-foreign-dlblpos-narrowing"],
    "roundtrip-imported",
  );
});
