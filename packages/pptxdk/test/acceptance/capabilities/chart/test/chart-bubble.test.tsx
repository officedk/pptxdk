import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, font, slide } from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { it } from "vitest";

it("rejects unequal X, Y and size vectors with an invalid-data diagnostic", async () => {
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "bubble" }).append(
      chart({
        groups: [
          {
            kind: "bubble",
            data: { kind: "xy" },
            series: [{ name: "Samples", x: [1], y: [2], size: [] }],
          },
        ],
      }),
    ),
  );
  await assert.rejects(
    createResolver([chartCapability])(doc),
    (error: unknown) => {
      assert.ok(error instanceof BuildError);
      assert.equal(
        error.diagnostics[0]?.code,
        "invalid-data",
        JSON.stringify(error.diagnostics),
      );
      return true;
    },
  );
});

it("binds signed bubble sizes to a third worksheet column in a shared XY plot", async () => {
  const { build } = await import("../../../test-helpers.ts");
  const { strFromU8, unzipSync } = await import("fflate");
  const result = await build(
    deck({ width: 480, height: 320 }).append(
      slide({ id: "sizes" }).append(
        chart({
          groups: [
            {
              kind: "scatter",
              data: { kind: "xy" },
              series: [{ name: "Reference", x: [1], y: [2] }],
            },
            {
              kind: "bubble",
              data: { kind: "xy" },
              bubbleScale: 150,
              sizeRepresents: "width",
              showNegativeBubbles: true,
              series: [
                {
                  name: "Samples",
                  x: [1, 2, 3],
                  y: [2, 4, 6],
                  size: [-4, null, 9],
                  invertIfNegative: true,
                },
              ],
            },
          ],
        }),
      ),
    ),
  );
  const parts = unzipSync(result.pptx);
  const { validatePptx } = await import("@pptxdk/validation");
  const file = await validatePptx(result.pptx);
  assert.deepEqual(file.errors, []);
  const observed = file.slides[0]?.objects[0]?.chart;
  assert.deepEqual(observed?.types, ["scatterChart", "bubbleChart"]);
  assert.deepEqual(observed?.series[1]?.size, [-4, null, 9]);
  assert.deepEqual(observed?.embeddedWorkbook?.series[1]?.size, [-4, null, 9]);
  const xml = strFromU8(parts["ppt/charts/chart1.xml"]!);
  const bubble = xml.split("<c:bubbleChart>")[1]?.split("</c:bubbleChart>")[0];
  assert.ok(bubble);
  assert.match(
    bubble,
    /<c:bubbleSize>.*?\$F\$2:\$F\$4.*?<c:pt idx="0"><c:v>-4<\/c:v>.*?<c:pt idx="2"><c:v>9<\/c:v>/u,
  );
  const workbook = unzipSync(
    parts[Object.keys(parts).find((key) => key.endsWith(".xlsx"))!]!,
  );
  const sheet = strFromU8(workbook["xl/worksheets/sheet1.xml"]!);
  for (const [row, expected] of [
    ["1", ["A", "B", "C", "D", "E", "F"]],
    ["2", ["B", "C", "D", "E", "F"]],
    ["3", ["D", "E"]],
    ["4", ["D", "E", "F"]],
  ] as const) {
    const rowXml = sheet.split(`<row r="${row}">`)[1]?.split("</row>")[0];
    assert.ok(rowXml);
    assert.deepEqual(
      [...rowXml.matchAll(/<c r="([A-Z]+)\d+"/gu)].map((m) => m[1]),
      expected,
    );
  }
  assert.match(sheet, /<c r="F2"><v>-4<\/v><\/c>/u);
  assert.match(sheet, /<c r="F4"><v>9<\/v><\/c>/u);
  assert.doesNotMatch(sheet, /<c r="F3"/u);
});

it("preserves incomplete bubble observations as gaps across native export and import", async () => {
  const { build } = await import("../../../test-helpers.ts");
  const { createImporter } = await import("@pptxdk/core/stages");
  const { validatePptx } = await import("@pptxdk/validation");
  const series = {
    name: "Samples",
    x: [1, null, 3, 4, 5],
    y: [4, 2, null, 3, 5],
    size: [6, 6, 6, null, 6],
  };
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "gaps" }).append(
      chart({
        groups: [{ kind: "bubble", data: { kind: "xy" }, series: [series] }],
      }),
    ),
  );
  const { pptx } = await build(doc);
  const imported = await createImporter([chartCapability])(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  for (const bytes of [pptx, (await build(imported.document)).pptx]) {
    const file = await validatePptx(bytes);
    assert.deepEqual(file.errors, []);
    const observed = file.slides[0]?.objects[0]?.chart;
    assert.equal(observed?.displayBlanksAs, "gap");
    for (const values of [
      observed?.series[0],
      observed?.embeddedWorkbook?.series[0],
    ]) {
      assert.deepEqual(values?.x, series.x);
      assert.deepEqual(values?.y, series.y);
      assert.deepEqual(values?.size, series.size);
    }
  }
});

it("keeps editable bubble inputs while chart-wide zero display plots incomplete sizes as unavailable", async () => {
  const { build } = await import("../../../test-helpers.ts");
  const { createImporter } = await import("@pptxdk/core/stages");
  const { validatePptx } = await import("@pptxdk/validation");
  const { strFromU8, unzipSync } = await import("fflate");
  const x = [1, null, 3, 4, 5];
  const y = [4, 2, null, 3, 5];
  const size = [6, 8, 7, null, 9];
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "editable" }).append(
      chart({
        displayBlanksAs: "zero",
        groups: [
          {
            kind: "bubble",
            data: { kind: "xy" },
            series: [{ name: "Samples", x, y, size }],
          },
          {
            kind: "scatter",
            data: { kind: "xy" },
            series: [{ name: "Reference", x: [1, 2], y: [3, null] }],
          },
        ],
      }),
    ),
  );
  const { pptx } = await build(doc);
  const imported = await createImporter([chartCapability])(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  for (const bytes of [pptx, (await build(imported.document)).pptx]) {
    const result = await validatePptx(bytes);
    assert.deepEqual(result.errors, []);
    const observed = result.slides[0]?.objects[0]?.chart;
    assert.equal(observed?.displayBlanksAs, "zero");
    assert.deepEqual(observed?.series[0]?.size, [6, null, null, null, 9]);
    assert.deepEqual(observed?.series[0]?.x, x);
    assert.deepEqual(observed?.series[0]?.y, y);
    assert.deepEqual(observed?.series[1]?.y, [3, null]);
    const files = unzipSync(bytes);
    const xml = strFromU8(files["ppt/charts/chart1.xml"]!);
    assert.match(xml, /<c:plotVisOnly val="0"\/>/u);
    const book = Object.entries(files).find(([part]) =>
      part.endsWith(".xlsx"),
    )![1];
    const sheet = strFromU8(unzipSync(book)["xl/worksheets/sheet1.xml"]!);
    assert.match(sheet, /<c r="D3"><v>8<\/v><\/c>/u);
    assert.match(sheet, /<c r="D4"><v>7<\/v><\/c>/u);
    assert.doesNotMatch(sheet, /<c r="(?:B3|C4|D5)"/u);
    assert.match(
      sheet,
      /<f>IF\(COUNT\(B3:D3\)=3,D3,NA\(\)\)<\/f><v>#N\/A<\/v>/u,
    );
  }
});

it("preserves stacked chart blank display beside an incomplete bubble series", async () => {
  const { build } = await import("../../../test-helpers.ts");
  const { validatePptx } = await import("@pptxdk/validation");
  const { createImporter } = await import("@pptxdk/core/stages");
  const { pptx } = await build(
    deck({ width: 480, height: 320 }).append(
      slide({ id: "stack" }).append(
        chart({
          axes: {
            period: { kind: "category" },
            amount: { kind: "value" },
            x: { kind: "value" },
            y: { kind: "value" },
          },
          groups: [
            {
              kind: "line",
              stacking: "stacked",
              axes: { category: "period", value: "amount" },
              data: { kind: "shared-categories", categories: ["A", "B"] },
              series: [{ name: "Indicator", values: [1, null] }],
            },
            {
              kind: "bubble",
              axes: { x: "x", y: "y" },
              data: { kind: "xy" },
              series: [
                { name: "Samples", x: [null, 2], y: [3, 4], size: [4, 2] },
              ],
            },
          ],
        }),
      ),
    ),
  );
  const imported = await createImporter([chartCapability])(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  for (const bytes of [pptx, (await build(imported.document)).pptx]) {
    const file = await validatePptx(bytes);
    assert.deepEqual(file.errors, []);
    const observed = file.slides[0]?.objects[0]?.chart;
    assert.equal(observed?.displayBlanksAs, "zero");
    assert.deepEqual(observed?.series[0]?.values, [1, null]);
    assert.deepEqual(observed?.series[1]?.size, [null, 2]);
  }
});

it("scales visible bubble area or diameter and outlines negative sizes", async () => {
  const { preview } = await import("../../../test-helpers.ts");
  for (const [sizeRepresents, scale, negatives, expectedRatio] of [
    ["area", 100, false, 2],
    ["width", 100, true, 4],
    ["width", 0, true, 0],
  ] as const) {
    const result = await preview(
      deck({ width: 480, height: 320 }).append(
        slide({ id: "plot" }).append(
          chart({
            legend: false,
            style: {
              fontFamily: font("Jost*", [
                {
                  weight: 400,
                  data: readFileSync(
                    new URL(
                      "../../../../assets/fonts/Jost-400-Book.ttf",
                      import.meta.url,
                    ),
                  ),
                },
              ]),
              position: "absolute",
              left: 10,
              top: 10,
              width: 460,
              height: 300,
            },
            groups: [
              {
                kind: "bubble",
                data: { kind: "xy" },
                sizeRepresents,
                bubbleScale: scale,
                showNegativeBubbles: negatives,
                series: [
                  {
                    name: "Circles",
                    color: "#BB1155",
                    x: [1, 2, 3, null, 5, 6, 7],
                    y: [1, 2, 3, 4, null, 6, 7],
                    size: [1, 4, -4, 4, 4, null, 0],
                  },
                ],
              },
            ],
          }),
        ),
      ),
    );
    assert.deepEqual(result.pages[0]?.errors, []);
    const circles = [
      ...(result.pages[0]?.svg ?? "").matchAll(/<circle\b[^>]+>/gu),
    ].map(([tag]) => tag);
    assert.equal(circles.length, scale === 0 ? 0 : negatives ? 3 : 2);
    if (scale === 0) continue;
    const radii = circles.map((tag) =>
      Number(tag.match(/\br="([^"]+)"/u)?.[1]),
    );
    assert.ok(radii[0]! > 0);
    assert.ok(Math.abs(radii[1]! / radii[0]! - expectedRatio) < 0.001);
    if (negatives) {
      assert.equal(radii[1], radii[2]);
      assert.match(circles[2]!, /fill="#FFFFFF"/iu);
      assert.match(circles[2]!, /stroke="#BB1155"/iu);
    }
  }
});

it("drops enabled 3D highlights locally while preserving editable bubble data", async () => {
  const { documentCapabilities } = await import("@pptxdk/core");
  const { createImporter } = await import("@pptxdk/core/stages");
  const { build } = await import("../../../test-helpers.ts");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "external" }).append(
      chart({
        groups: [
          {
            kind: "bubble",
            data: { kind: "xy" },
            sizeRepresents: "width",
            bubbleScale: 120,
            showNegativeBubbles: true,
            series: [
              {
                name: "Observations",
                x: [1, 2, 3],
                y: [4, 5, 6],
                size: [-9, null, 16],
                points: { 2: { color: "#225599", invertIfNegative: false } },
                trendlines: [{ type: "linear" }],
                errorBars: {
                  x: { type: "fixed", value: 2 },
                  y: { type: "fixed", value: 3 },
                },
              },
            ],
          },
        ],
      }),
    ),
  );
  const parts = unzipSync((await build(doc)).pptx);
  const path = "ppt/charts/chart1.xml";
  const original = strFromU8(parts[path]!);
  const external = (value: number) =>
    original
      .replace("</c:bubbleSize>", `</c:bubbleSize><c:bubble3D val="${value}"/>`)
      .replace("</c:dPt>", `<c:bubble3D val="${value}"/></c:dPt>`)
      .replace("</c:ser>", `</c:ser><c:bubble3D val="${value}"/>`);
  parts[path] = strToU8(external(0));
  const flat = await createImporter(documentCapabilities)(zipSync(parts));
  assert.deepEqual(flat.report.diagnostics, []);
  parts[path] = strToU8(external(1));
  const result = await createImporter(documentCapabilities)(zipSync(parts));
  assert.deepEqual(
    result.report.diagnostics
      .filter((d) => d.code === "unsupported-mechanism")
      .map((d) => d.localName),
    ["bubble3D", "bubble3D", "bubble3D"],
  );
  const rebuilt = strFromU8(
    unzipSync((await build(result.document)).pptx)[path]!,
  );
  assert.match(rebuilt, /<c:bubbleChart>/u);
  // The dropped 3D highlight is replaced by the materialized flat default.
  assert.match(rebuilt, /<c:bubble3D val="0"\/>/u);
  assert.doesNotMatch(rebuilt, /<c:bubble3D val="1"\/>/u);
  assert.match(rebuilt, /<c:pt idx="0"><c:v>-9<\/c:v>/u);
  assert.match(rebuilt, /<c:pt idx="2"><c:v>16<\/c:v>/u);
  assert.match(rebuilt, /<c:trendline>/u);
  assert.equal((rebuilt.match(/<c:errBars>/gu) ?? []).length, 2);
});

it("writes direct positive gradients and white negative bubbles with editable gradient fills", async () => {
  const { linearGradient, radialGradient } =
    await import("@pptxdk/core/document");
  const { build } = await import("../../../test-helpers.ts");
  const { strFromU8, unzipSync } = await import("fflate");
  const linear = linearGradient(45, "accent1", "#00AA44");
  const radial = radialGradient("#CC7788", "accent2");
  for (const showNegativeBubbles of [true, false]) {
    const bytes = (
      await build(
        deck({ width: 400, height: 300 }).append(
          slide({ id: "native" }).append(
            chart({
              groups: [
                {
                  kind: "bubble",
                  data: { kind: "xy" },
                  showNegativeBubbles,
                  series: [
                    {
                      name: "Ink",
                      x: [1, 2, 3, 4],
                      y: [2, 3, 4, 5],
                      size: [1, -1, 1, -1],
                      color: linear,
                      line: { color: "#123456", width: 2 },
                      points: {
                        1: {
                          color: radial,
                          line: { color: "#BBAA00", width: 3 },
                        },
                        2: { color: "#112233" },
                        3: { invertIfNegative: false },
                      },
                    },
                  ],
                },
              ],
            }),
          ),
        ),
      )
    ).pptx;
    const xml = strFromU8(unzipSync(bytes)["ppt/charts/chart1.xml"]!);
    const shapes = [...xml.matchAll(/<c:spPr>(.*?)<\/c:spPr>/gu)].map(
      (m) => m[1]!,
    );
    const series = shapes.find((x) => x.includes("123456"))!;
    const point = shapes.find((x) => x.includes("BBAA00"))!;
    assert.match(series, /^<a:gradFill/u);
    assert.ok(series.includes("<a:lin "));
    assert.doesNotMatch(series, /fillOverlay/u);
    assert.ok(point.includes("<a:path "));
    if (showNegativeBubbles) {
      assert.match(
        point,
        /^<a:solidFill><a:srgbClr val="FFFFFF"\/><\/a:solidFill><a:ln .*?<\/a:ln><a:effectLst><a:fillOverlay blend="screen"><a:gradFill/u,
      );
    } else {
      assert.match(point, /^<a:gradFill/u);
      assert.doesNotMatch(point, /fillOverlay/u);
    }
    const { createImporter } = await import("@pptxdk/core/stages");
    const { documentCapabilities } = await import("@pptxdk/core");
    const imported = await createImporter(documentCapabilities)(bytes);
    assert.deepEqual(imported.report.diagnostics, []);
    const rebuilt = strFromU8(
      unzipSync((await build(imported.document)).pptx)[
        "ppt/charts/chart1.xml"
      ]!,
    );
    for (const shape of [series, point]) assert.ok(rebuilt.includes(shape));
    assert.equal((xml.match(/<c:dPt>/gu) ?? []).length, 3);
  }
});
