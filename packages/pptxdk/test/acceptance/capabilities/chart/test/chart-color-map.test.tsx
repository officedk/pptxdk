import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { chart, deck, slide, type ChartProps } from "@pptxdk/core/document";
import { BuildError, defaultColorMap } from "@pptxdk/core/kernel";
import {
  CodegenError,
  createCodegen,
  createImporter,
  createResolver,
  emit,
} from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import {
  Chart,
  Deck,
  Slide,
  expandDocument,
  paint,
} from "../../../adapters.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const resolve = createResolver(documentCapabilities);
const importPptx = createImporter(documentCapabilities);
const codegen = createCodegen(documentCapabilities);
const chartPath = "ppt/charts/chart1.xml";
const mapping = {
  ...defaultColorMap,
  accent1: "accent2",
  accent2: "accent3",
  accent3: "accent4",
} as const;

const pie: ChartProps = {
  plotArea: { left: 10, top: 10, width: 160, height: 160 },
  style: { position: "absolute", top: 20, width: 180, height: 180 },
  groups: [
    {
      kind: "pie",
      data: { kind: "shared-categories", categories: ["A", "B", "C"] },
      series: [
        {
          name: "Market",
          values: [1, 1, 1],
          points: {
            2: {
              color: {
                color: { slot: "accent3", lumMod: 0.5, lumOff: 0.25 },
                alpha: 0.5,
              },
            },
          },
        },
      ],
    },
  ],
};
const mapped: ChartProps = {
  ...pie,
  colorMapOverride: mapping,
  style: { ...pie.style, left: 20 },
};
const unmapped: ChartProps = { ...pie, style: { ...pie.style, left: 220 } };
function vanillaDeck(left: ChartProps = mapped) {
  return deck({ width: 420, height: 220 }).append(
    slide({ id: "colors" }).append(chart(left), chart(unmapped)),
  );
}

async function pieColors(document: Parameters<typeof resolve>[0]) {
  const preview = await paint(await resolve(document));
  assert.deepEqual(preview.pages[0]?.errors, []);
  const svg = preview.pages[0]?.svg ?? "";
  return Array.from(
    svg.matchAll(/<path[^>]* fill="([^"]+)" fill-opacity="([^"]+)"/gu),
    ([, color, opacity]) => [color, opacity],
  );
}

const expectedColors = [
  ["#C0504D", "1"],
  ["#9BBB59", "1"],
  ["#7E62A1", "0.5"],
  ["#4F81BD", "1"],
  ["#C0504D", "1"],
  ["#97B852", "0.5"],
];

it("applies a chart color map to explicit and automatic slice colors without changing its neighbor", async () => {
  const vanilla = vanillaDeck();
  const react = await expandDocument(
    <Deck width={420} height={220}>
      <Slide id="colors">
        <Chart {...mapped} />
        <Chart {...unmapped} />
      </Slide>
    </Deck>,
  );

  for (const document of [vanilla, react]) {
    assert.deepEqual(await pieColors(document), expectedColors);
    const { pptx } = await emit(await resolve(document));
    const parts = unzipSync(pptx);
    const left = strFromU8(parts[chartPath]!);
    const right = strFromU8(parts["ppt/charts/chart2.xml"]!);
    assert.match(
      left,
      /<c:roundedCorners[^>]*\/><c:clrMapOvr\b[^>]*accent1="accent2"[^>]*\/><c:chart>/u,
    );
    assert.doesNotMatch(right, /<c:clrMapOvr\b/u);
    assert.match(
      left,
      /<a:schemeClr val="accent3"><a:lumMod val="50000"\/><a:lumOff val="25000"\/><a:alpha val="50000"\/><\/a:schemeClr>/u,
    );
    const validation = await validatePptx(pptx);
    assert.deepEqual(validation.errors, []);
    assert.deepEqual(
      validation.slides[0]?.objects.map(({ chart }) => chart?.colorMapOverride),
      [mapping, undefined],
    );
  }
});

it("keeps a chart editable when its chartSpace color override is invalid", async () => {
  const { pptx } = await emit(await resolve(vanillaDeck()));
  const parts = unzipSync(pptx);
  const chartXml = strFromU8(parts[chartPath]!);
  for (const [replacement, slot] of [
    ["", "accent1"],
    [' accent1="invalid"', "accent1"],
    [' accent1="accent2" extra="accent3"', "extra"],
  ] as const) {
    parts[chartPath] = strToU8(
      chartXml.replace(' accent1="accent2"', replacement),
    );
    const invalid = zipSync(parts);
    const imported = await importPptx(invalid);
    const chartDiagnostics = imported.report.diagnostics.filter(
      ({ location }) => location.part === chartPath,
    );
    assert.deepEqual(
      chartDiagnostics.map(({ code, disposition, location }) => [
        code,
        disposition,
        location.xpath,
      ]),
      [
        [
          "invalid-xml-value",
          "recovered",
          `/c:chartSpace/c:clrMapOvr/@${slot}`,
        ],
      ],
    );
    assert.deepEqual(await pieColors(imported.document), [
      ...expectedColors.slice(3),
      ...expectedColors.slice(3),
    ]);
    const validation = await validatePptx(invalid);
    assert.ok(
      validation.errors.some(
        ({ code, part }) =>
          code === "invalid-chart-color-map" && part === chartPath,
      ),
    );
  }
});

it("preserves a chart color map through import and both strictly compiled source rebuilds", async () => {
  const { pptx } = await emit(await resolve(vanillaDeck()));
  const imported = await importPptx(pptx);
  assert.deepEqual(
    imported.report.diagnostics.filter(
      ({ location }) => location.part === chartPath,
    ),
    [],
  );
  assert.deepEqual(await pieColors(imported.document), expectedColors);

  const scenarioId = "chart-color-map";
  const targets = ["vanilla", "react"] as const;
  const rebuiltPackages: Uint8Array[] = [];
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    targets.map((target) => ({
      scenarioId,
      originLabel: "roundtrip-imported" as const,
      result: codegen(imported.document, { target }),
      assertRebuilt(_validation, rebuilt) {
        const xml = strFromU8(unzipSync(rebuilt)[chartPath]!);
        assert.match(xml, /<c:clrMapOvr\b[^>]*accent1="accent2"/u);
        rebuiltPackages.push(rebuilt);
      },
    })),
    [scenarioId],
    "roundtrip-imported",
  );
  assert.equal(batch.typecheckedCaseCount, 2);
  assert.equal(batch.relocatedRebuildCount, 2);
  for (const rebuilt of rebuiltPackages) {
    assert.deepEqual(
      await pieColors((await importPptx(rebuilt)).document),
      expectedColors,
    );
  }
});

it("rejects incomplete maps, invalid slots, and the master shorthand before resolving or printing charts", async () => {
  const { accent1: _accent1, ...incomplete } = mapping;
  for (const badMap of [
    incomplete,
    { ...mapping, accent1: "bg1" },
    { ...mapping, extra: "accent1" },
    "master",
  ]) {
    const malformed = vanillaDeck({
      ...mapped,
      colorMapOverride: badMap as typeof mapping,
    });
    await assert.rejects(
      () => resolve(malformed),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-prop",
    );
    for (const target of ["vanilla", "react"] as const) {
      assert.throws(
        () => codegen(malformed, { target }),
        (error) =>
          error instanceof CodegenError &&
          error.diagnostics[0]?.code === "unexpressible-value" &&
          error.diagnostics[0].field?.split(".")[0] === "colorMapOverride",
      );
    }
  }
});

it("cycles default series colors through the chart map or the inherited page map", async () => {
  const column: ChartProps = {
    style: pie.style,
    axes: {
      category: { kind: "category", visible: false },
      value: { kind: "value", visible: false },
    },
    groups: [
      {
        kind: "column",
        axes: { category: "category", value: "value" },
        data: { kind: "shared-categories", categories: ["Q1"] },
        series: [
          { name: "Actual", values: [6] },
          { name: "Target", values: [4] },
        ],
      },
    ],
  };
  const document = deck({ width: 420, height: 220 }).append(
    slide({
      id: "series-colors",
      colorMapOverride: { ...defaultColorMap, accent1: "accent6" },
    }).append(
      chart({ ...column, style: mapped.style, colorMapOverride: mapping }),
      chart({ ...column, style: unmapped.style }),
    ),
  );
  const preview = await paint(await resolve(document));
  assert.deepEqual(preview.pages[0]?.errors, []);
  const svg = preview.pages[0]?.svg ?? "";
  assert.deepEqual(
    Array.from(
      svg.matchAll(/<rect[^>]* fill="(#[A-F0-9]+)" fill-opacity="1"/gu),
      ([, color]) => color,
    ),
    ["#C0504D", "#9BBB59", "#F79646", "#C0504D"],
  );
});
