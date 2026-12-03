import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, font, slide } from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import {
  createCodegen,
  createImporter,
  createResolver,
  emit,
} from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, zipSync, unzipSync } from "fflate";
import { it } from "vitest";

import { paint } from "../../../adapters.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const hlc = {
  kind: "stock",
  data: { kind: "shared-categories", categories: ["M", "T", "W"] },
  close: { name: "Settlement", values: [13, null, 11] },
  low: { name: "Floor", values: [10, null, 9] },
  high: { name: "Ceiling", values: [15, null, 12] },
} as const;

it("writes high, low and close in price order while preserving a closed market day", async () => {
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "prices" }).append(
      chart({
        groups: [hlc],
        style: { width: 420, height: 280 },
      }),
    ),
  );
  const result = await emit(await createResolver([chartCapability])(doc));
  const xml = strFromU8(unzipSync(result.pptx)["ppt/charts/chart1.xml"]!);
  assert.match(xml, /<c:stockChart>/u);
  assert.deepEqual(
    [...xml.matchAll(/<c:tx><c:strRef>.*?<c:v>(.*?)<\/c:v>/gu)].map(
      (m) => m[1],
    ),
    ["Ceiling", "Floor", "Settlement"],
  );
  assert.equal(
    xml.match(
      /<c:ptCount val="3"\/><c:pt idx="0"><c:v>\d+<\/c:v><\/c:pt><c:pt idx="2">/gu,
    )?.length,
    3,
  );
  assert.match(xml, /<c:dispBlanksAs val="gap"\/>/u);
  assert.match(xml, /<c:hiLowLines\/>/u);
  assert.match(xml, /<c:symbol val="dot"\/>/u);
  assert.doesNotMatch(xml, /<c:upDownBars>/u);
});

it("keeps a holiday unplotted and editable while the indicator uses chart-wide zero display", async () => {
  const axes = { category: "day", value: "price" } as const;
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "prices" }).append(
      chart({
        axes: { day: { kind: "category" }, price: { kind: "value" } },
        displayBlanksAs: "zero",
        groups: [
          { ...hlc, axes, open: { name: "Open", values: [12, null, 10] } },
          {
            kind: "line",
            axes,
            data: hlc.data,
            series: [{ name: "Indicator", values: [1, null, 3] }],
          },
        ],
        style: { width: 420, height: 280 },
      }),
    ),
  );
  const resolve = createResolver([chartCapability]);
  const pptx = (await emit(await resolve(doc))).pptx;
  const restored = await createImporter([chartCapability])(pptx);
  for (const bytes of [
    pptx,
    (await emit(await resolve(restored.document))).pptx,
  ]) {
    const files = unzipSync(bytes);
    const xml = strFromU8(files["ppt/charts/chart1.xml"]!);
    assert.match(xml, /<c:dispBlanksAs val="zero"\/>/u);
    const stock = xml.match(/<c:stockChart>(.*?)<\/c:stockChart>/su)![1]!;
    assert.equal(
      stock.match(/<c:pt idx="1"><c:v>#N\/A<\/c:v><\/c:pt>/gu)?.length,
      4,
    );
    const indicator = xml.match(/<c:lineChart>(.*?)<\/c:lineChart>/su)![1]!;
    assert.doesNotMatch(indicator, /#N\/A/u);
    const book = Object.entries(files).find(([part]) =>
      part.endsWith(".xlsx"),
    )![1];
    const sheet = strFromU8(unzipSync(book)["xl/worksheets/sheet1.xml"]!);
    assert.deepEqual(
      [...sheet.matchAll(/<c r="([A-Z]+3)" t="e"><v>#N\/A<\/v><\/c>/gu)].map(
        (m) => m[1],
      ),
      ["B3", "C3", "D3", "E3"],
    );
    const result = await validatePptx(bytes);
    assert.deepEqual(result.errors, []);
    assert.deepEqual(
      result.slides[0]?.objects[0]?.chart?.embeddedWorkbook?.series[0]?.values,
      [12, null, 10],
    );
  }
});

it("rejects partial or inconsistent market observations with invalid-data", async () => {
  const resolve = createResolver([chartCapability]);
  for (const patch of [
    { high: { ...hlc.high, values: [null, null, 12] } },
    { low: { ...hlc.low, values: [16, null, 9] } },
    { close: { ...hlc.close, values: [16, null, 11] } },
    { open: { name: "Opening", values: [9, null, 11] } },
    { open: { name: "Opening", values: [null, null, 11] } },
  ]) {
    const doc = deck({ width: 480, height: 320 }).append(
      slide({ id: "prices" }).append(
        chart({
          groups: [{ ...hlc, ...patch }],
          style: { width: 420, height: 280 },
        }),
      ),
    );
    await assert.rejects(resolve(doc), (error: unknown) => {
      assert.ok(error instanceof BuildError);
      const diagnostic = error.diagnostics[0];
      assert.ok(diagnostic?.code === "invalid-data");
      assert.equal(
        diagnostic.field,
        `groups.0.${Object.keys(patch)[0]}.values.0`,
      );
      return true;
    });
  }
});

it("identifies unsupported group options on a stock chart by field", async () => {
  const resolve = createResolver([chartCapability]);
  for (const [key, value] of [
    ["varyColors", true],
    ["series", []],
    ["gapWidth", 1],
  ] as const) {
    const doc = deck({ width: 480, height: 320 }).append(
      slide({ id: "prices" }).append(
        chart({
          groups: [{ ...hlc, open: hlc.close, [key]: value }],
          style: { width: 420, height: 280 },
        }),
      ),
    );
    await assert.rejects(resolve(doc), (error: unknown) => {
      assert.ok(error instanceof BuildError);
      assert.equal(error.diagnostics[0]?.code, "invalid-prop");
      assert.equal(error.diagnostics[0]?.field, `groups.0.${key}`);
      return true;
    });
  }
});

it("recovers only dirty observations when reading editable stock caches", async () => {
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "prices" }).append(
      chart({
        groups: [
          {
            ...hlc,
            data: {
              kind: "shared-categories",
              categories: ["M", "T", "W", "T"],
            },
            high: { name: "Top", values: [15, 14, 12, 15] },
            low: { name: "Bottom", values: [10, 11, 9, 11] },
            close: { name: "Last", values: [13, 12, 11, 15] },
          },
        ],
        style: { width: 420, height: 280 },
      }),
    ),
  );
  const resolve = createResolver([chartCapability]);
  const files = unzipSync((await emit(await resolve(doc))).pptx);
  const key = "ppt/charts/chart1.xml";
  files[key] = strToU8(
    strFromU8(files[key]!)
      .replace('<c:pt idx="0"><c:v>13</c:v>', '<c:pt idx="0"><c:v>21</c:v>')
      .replace('<c:pt idx="1"><c:v>14</c:v></c:pt>', ""),
  );
  const { document, report } = await createImporter([chartCapability])(
    zipSync(files),
  );
  assert.equal(
    report.diagnostics.filter(
      (d) =>
        d.code === "invalid-xml-value" &&
        d.disposition === "recovered" &&
        d.attributeOrElement === "c:val",
    ).length,
    2,
  );
  const restored = strFromU8(
    unzipSync((await emit(await resolve(document))).pptx)[key]!,
  );
  assert.equal(
    restored.match(
      /<c:ptCount val="4"\/><c:pt idx="2"><c:v>\d+<\/c:v><\/c:pt><c:pt idx="3">/gu,
    )?.length,
    3,
  );
  assert.match(restored, /<c:stockChart>/u);
});

it("rebuilds date-axis volume, OHLC and indicator series from both source targets", async () => {
  const { stockScenario, assertStockFile, assertStockPaint } =
    await import("./stock-scenario.tsx");
  const { runCapabilityScenario } =
    await import("../../../acceptance-runner.ts");
  const { verifyBatchGeneratedSourcesAndRelocatedRebuilds } =
    await import("../../../codegen-batch-acceptance.ts");
  const { documentCapabilities } = await import("@pptxdk/core");
  const { createCodegen } = await import("@pptxdk/core/stages");
  const { roundtrip, runs } = await runCapabilityScenario(stockScenario);
  for (const run of [...runs, roundtrip]) {
    assertStockFile(run.pptx);
    assertStockPaint(run.preview.pages[0]!.svg!, run.preview.pages[1]!.svg!);
    assert.ok(
      run.preview.pages.every((page) => page.png instanceof Uint8Array),
    );
  }
  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: stockScenario.id,
      originLabel: "roundtrip-imported",
      result: codegen(roundtrip.importedDocument, { target }),
      assertRebuilt(_validation, pptx) {
        assertStockFile(pptx);
      },
    })),
    [stockScenario.id],
    "roundtrip-imported",
  );
  assert.deepEqual(batch, {
    typecheckedCaseCount: 2,
    relocatedRebuildCount: 2,
  });
});

it("supports stock chart group, slot, and point dataLabels across resolve, emit, paint, import, validation, and codegen", async () => {
  const jostFont = font("Jost*", [
    {
      data: readFileSync(
        new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
  ]);
  const resolveDoc = createResolver(documentCapabilities);
  const importDoc = createImporter(documentCapabilities);
  const codegen = createCodegen(documentCapabilities);

  const doc = deck({ width: 640, height: 360 }).append(
    slide({ id: "stock-labels" }).append(
      chart({
        style: { width: 600, height: 320, fontFamily: jostFont },
        groups: [
          {
            kind: "stock",
            data: { kind: "shared-categories", categories: ["M", "T", "W"] },
            dataLabels: { position: "top", value: true },
            high: {
              name: "Ceiling",
              values: [15, null, 18],
              dataLabels: {
                position: "center",
                value: true,
                style: { color: "#7C2D12" },
              },
            },
            low: { name: "Floor", values: [10, null, 9] },
            close: {
              name: "Settlement",
              values: [13, null, 14],
              dataLabels: { value: true, style: { color: "#1E40AF" } },
              points: {
                2: {
                  dataLabels: {
                    text: "CLOSE_PEAK",
                    position: "center",
                    style: { color: "#196345" },
                  },
                },
              },
            },
          },
        ],
      }),
    ),
  );

  const resolution = await resolveDoc(doc);
  const emitted = await emit(resolution, { embedFonts: "subset" });
  const chartXml = strFromU8(unzipSync(emitted.pptx)["ppt/charts/chart1.xml"]!);
  assert.match(chartXml, /<c:dLblPos val="t"\/>/u);
  assert.match(chartXml, /<c:dLblPos val="ctr"\/>/u);

  const validation = await validatePptx(emitted.pptx);
  assert.deepEqual(validation.errors, []);

  const preview = await paint(resolution);
  const page = preview.pages[0]!;
  assert.deepEqual(page.errors, []);
  assert.ok(page.png instanceof Uint8Array && page.png.byteLength > 0);
  const svg = page.svg ?? "";
  // "CLOSE_PEAK" has 10 non-whitespace glyphs in Jost.
  assert.equal(svg.match(/<path d="[^"]*" fill="#196345"/gu)?.length, 10);
  // High slot values "15" and "18" have 2 + 2 = 4 glyphs.
  assert.equal(svg.match(/<path d="[^"]*" fill="#7C2D12"/gu)?.length, 4);
  // Close slot value "13" has 2 glyphs (point 2 is overridden by CLOSE_PEAK).
  assert.equal(svg.match(/<path d="[^"]*" fill="#1E40AF"/gu)?.length, 2);

  const roundtripped = await importDoc(emitted.pptx);
  assert.deepEqual(roundtripped.report.diagnostics, []);

  const foreignFiles = unzipSync(emitted.pptx);
  foreignFiles["ppt/charts/chart1.xml"] = strToU8(
    strFromU8(foreignFiles["ppt/charts/chart1.xml"]!).replace(
      /<c:dLblPos val="ctr"\/>/u,
      '<c:dLblPos val="t"/>',
    ),
  );
  const foreignImported = await importDoc(zipSync(foreignFiles));
  assert.deepEqual(foreignImported.report.diagnostics, []);
  const importedSlide = (
    foreignImported.document.children as readonly {
      type?: string;
      kind?: string;
      children: readonly {
        type?: string;
        kind?: string;
        props: Record<string, unknown>;
      }[];
    }[]
  ).find((node) => node.type === "slide" || node.kind === "slide");
  const importedChart = importedSlide?.children.find(
    (node) => node.type === "chart" || node.kind === "chart",
  );
  assert.ok(importedChart);
  const importedGroups = importedChart.props["groups"] as readonly Record<
    string,
    unknown
  >[];
  assert.equal(importedGroups[0]?.["kind"], "stock");
  const importedHigh = importedGroups[0]?.["high"] as Record<string, unknown>;
  assert.equal(
    (importedHigh["dataLabels"] as Record<string, unknown> | undefined)?.[
      "position"
    ],
    "top",
  );

  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "chart-stock-data-labels",
      originLabel: "roundtrip-imported",
      result: codegen(roundtripped.document, {
        target,
      }),
      assertRebuilt: async (rebuiltValidation, pptx) => {
        assert.deepEqual(rebuiltValidation.errors, []);
        const rebuiltXml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
        assert.match(rebuiltXml, /<c:dLblPos val="t"\/>/u);
        assert.match(rebuiltXml, /<c:dLblPos val="ctr"\/>/u);
      },
    })),
    ["chart-stock-data-labels"],
    "roundtrip-imported",
  );
  assert.deepEqual(batch, {
    typecheckedCaseCount: 2,
    relocatedRebuildCount: 2,
  });
});
