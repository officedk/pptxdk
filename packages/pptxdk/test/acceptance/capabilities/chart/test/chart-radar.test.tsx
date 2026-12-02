import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import {
  createResolver,
  createImporter,
  createCodegen,
  emit,
} from "@pptxdk/core/stages";
import { strFromU8, unzipSync } from "fflate";
import { it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";
import {
  assertRadarFile,
  assertRadarPaint,
  radarScenario,
} from "./radar-scenario.tsx";

const data = {
  kind: "shared-categories",
  categories: ["North", "East", "South", "West"],
} as const;
const series = [{ name: "Base", values: [2, 4, 3, 1] }] as const;

it("emits radar styles over one editable category and value axis pair", async () => {
  const groups = [
    { kind: "radar", filled: true, data, series },
    { kind: "radar", markers: true, data, series },
    { kind: "radar", data, series },
  ] as const;
  const resolve = createResolver([chartCapability]);
  const doc = deck({ width: 480, height: 320 }).append(
    slide({ id: "radar" }).append(
      chart({ groups, style: { width: 360, height: 280 } }),
    ),
  );
  const result = await emit(await resolve(doc));
  const xml = strFromU8(unzipSync(result.pptx)["ppt/charts/chart1.xml"]!);
  assert.deepEqual(
    [...xml.matchAll(/<c:radarStyle val="([^"]+)"/g)].map((m) => m[1]),
    ["filled", "marker", "standard"],
  );
  assert.equal(xml.match(/<c:catAx>/g)?.length, 1);
  assert.equal(xml.match(/<c:valAx>/g)?.length, 1);
  const imported = await createImporter([chartCapability])(result.pptx);
  assert.deepEqual(
    imported.report.diagnostics.filter((d) => d.disposition === "omitted"),
    [],
  );
  const reopened = await emit(await resolve(imported.document));
  const restoredXml = strFromU8(
    unzipSync(reopened.pptx)["ppt/charts/chart1.xml"]!,
  );
  assert.deepEqual(
    [...restoredXml.matchAll(/<c:radarStyle val="([^"]+)"/g)].map((m) => m[1]),
    ["filled", "marker", "standard"],
  );
});

it("paints a radial grid once under both groups and preserves the editable workbook on import", async () => {
  const { runs, roundtrip } = await runCapabilityScenario(radarScenario);
  for (const run of [...runs, roundtrip]) {
    assertRadarFile(run.pptx);
    assertRadarPaint(run.preview.pages[0]!.svg!);
  }
  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: radarScenario.id,
      originLabel: "roundtrip-imported",
      result: codegen(roundtrip.importedDocument, { target }),
      assertRebuilt(_validation, pptx) {
        assertRadarFile(pptx);
      },
    })),
    [radarScenario.id],
    "roundtrip-imported",
  );
  assert.deepEqual(batch, {
    typecheckedCaseCount: 2,
    relocatedRebuildCount: 2,
  });
});

it("rejects incompatible polar axes and series declarations at resolve", async () => {
  const resolve = createResolver([chartCapability]);
  const group = { kind: "radar", data, series } as const;
  const axes = {
    category: { kind: "category" },
    value: { kind: "value" },
  } as const;
  for (const invalid of [
    { axes, groups: [group, { ...group, kind: "line" }] },
    {
      axes: { ...axes, value: { kind: "value", position: "left" } },
      groups: [group],
    },
    {
      axes: { ...axes, category: { kind: "category", crosses: "min" } },
      groups: [group],
    },
    {
      axes: { ...axes, value: { kind: "value", crossesAt: 2 } },
      groups: [group],
    },
    {
      axes: { ...axes, value: { kind: "value", crossBetween: "between" } },
      groups: [group],
    },
    { groups: [group], displayBlanksAs: "span" },
    { groups: [group], dataTable: true },
    { groups: [{ ...group, filled: true, markers: false }] },
    {
      groups: [
        { ...group, filled: true, series: [{ ...series[0], marker: false }] },
      ],
    },
    {
      groups: [
        {
          ...group,
          filled: true,
          series: [{ ...series[0], points: { 0: { marker: true } } }],
        },
      ],
    },
    ...["smooth", "trendlines", "errorBars"].map((key) => ({
      groups: [{ ...group, series: [{ ...series[0], [key]: true }] }],
    })),
  ]) {
    const doc = deck({ width: 480, height: 320 }).append(
      slide({ id: "radar" }).append(chart(invalid as never)),
    );
    await assert.rejects(resolve(doc), { name: "BuildError" });
  }
});
