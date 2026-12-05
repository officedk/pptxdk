import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { chartCapability } from "#/capabilities/chart/chart.ts";
import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import { chart, deck, font, slide, text } from "#/document/document.ts";
import { createResolver, emit } from "#/document/stages.ts";
import { createImporter } from "#/import/index.ts";
import { createMorphScope } from "#/kernel/capability.ts";
import { CommonContainer } from "#/kernel/document.ts";

describe("chart capability codegen", () => {
  it("generates vanilla and react source preserving groups, axes, three-state data ([] vs null vs 0), trendlines, errorBars, styles, and placeholders", () => {
    const morphScope = createMorphScope();
    const chartFont = font("ChartSans");

    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "charts-overview" }).append(
        chart({
          id: "combo-chart",
          name: "Combo Overview",
          placeholder: "chart",
          link: { url: "https://example.com/report" },
          title: {
            text: "Revenue & Margin",
            style: { fontSize: 16, fontWeight: "bold", color: "#0F172A" },
          },
          displayBlanksAs: "gap",
          legend: {
            position: "bottom",
            overlay: true,
            layout: { left: 20, top: 10 },
            entries: { 0: { hidden: true } },
          },
          plotArea: {
            layout: { left: 48, top: 44, width: 420, height: 220 },
            fill: {
              type: "radial-gradient",
              stops: [
                { position: 0, color: "accent1" },
                { position: 1, color: "#FFFFFF" },
              ],
            },
          },
          style: {
            position: "absolute",
            left: 40,
            top: 48,
            width: 520,
            height: 320,
            fontFamily: chartFont,
            fontSize: 11,
            color: { slot: "accent1", lumMod: 0.6, lumOff: 0.4 },
          },
          axes: {
            period: { kind: "category", title: "Period" },
            amount: { kind: "value", position: "left", min: 0, max: 100 },
            margin: {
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
                categories: ["Q1", "Q2", "Q3"],
              },
              series: [
                {
                  name: "ZeroAndNull",
                  values: [0, null, 75],
                  points: {
                    0: { color: "#1D4ED8", dataLabels: { value: true } },
                  },
                  trendlines: [
                    {
                      type: "linear",
                      displayEquation: true,
                      displayRSquared: true,
                    },
                  ],
                  errorBars: {
                    type: "custom",
                    include: "both",
                    plus: [5, null, 8],
                    minus: [2, 0, 4],
                  },
                },
              ],
            },
            {
              kind: "line",
              axes: { category: "period", value: "margin" },
              data: {
                kind: "shared-categories",
                categories: ["Q1", "Q2", "Q3"],
              },
              series: [
                {
                  name: "Rate",
                  smooth: true,
                  values: [0.15, 0.25, 0.4],
                },
              ],
            },
          ],
        }),
        chart({
          id: "empty-named-series",
          style: {
            position: "absolute",
            left: 580,
            top: 48,
            width: 340,
            height: 320,
          },
          groups: [
            {
              kind: "doughnut",
              data: { kind: "independent-categories" },
              series: [
                { name: "EmptyRing", categories: [], values: [] },
                { name: "FilledRing", categories: ["A"], values: [0] },
              ],
            },
          ],
        }),
        chart({
          id: "empty-scatter",
          morphKey: morphScope.handle("sales-chart"),
          style: {
            position: "absolute",
            left: 40,
            top: 380,
            width: 300,
            height: 140,
          },
          groups: [
            {
              kind: "scatter",
              data: { kind: "xy" },
              series: [
                { name: "EmptyXY", x: [], y: [] },
                {
                  name: "MeasuredXY",
                  x: [0, 2],
                  y: [null, 5],
                  errorBars: {
                    x: { type: "fixed", value: 0.5 },
                    y: { type: "standardError", include: "both" },
                  },
                },
              ],
            },
          ],
        }),
      ),
    );

    const generate = createCodegen(documentCapabilities);

    const vanilla = generate(doc, { target: "vanilla" });
    const vanillaSource = vanilla.files[vanilla.entry];
    assert.equal(typeof vanillaSource, "string");
    if (typeof vanillaSource !== "string") return;

    assert.match(vanillaSource, /chart\(\s*\{/u);
    assert.match(vanillaSource, /placeholder: "chart"/u);
    assert.match(vanillaSource, /morphScope\.handle\("sales-chart"\)/u);
    assert.match(vanillaSource, /lighter\("accent1", 0\.4\)/u);
    assert.match(vanillaSource, /displayBlanksAs: "gap"/u);
    assert.match(vanillaSource, /position: "bottom"/u);
    assert.match(vanillaSource, /values: \[0, null, 75\]/u);
    assert.match(vanillaSource, /plus: \[5, null, 8\]/u);
    assert.match(vanillaSource, /minus: \[2, 0, 4\]/u);
    assert.match(
      vanillaSource,
      /\{ name: "EmptyRing", categories: \[\], values: \[\] \}/u,
    );
    assert.match(
      vanillaSource,
      /\{ name: "FilledRing", categories: \["A"\], values: \[0\] \}/u,
    );
    assert.match(vanillaSource, /\{ name: "EmptyXY", x: \[\], y: \[\] \}/u);
    assert.match(vanillaSource, /x: \[0, 2\]/u);
    assert.match(vanillaSource, /y: \[null, 5\]/u);

    const react = generate(doc, { target: "react" });
    const reactSource = react.files[react.entry];
    assert.equal(typeof reactSource, "string");
    if (typeof reactSource !== "string") return;

    assert.match(reactSource, /<Chart\b/u);
    assert.match(reactSource, /id="combo-chart"/u);
    assert.match(reactSource, /placeholder="chart"/u);
    assert.match(reactSource, /values: \[0, null, 75\]/u);
    assert.match(
      reactSource,
      /\{ name: "EmptyRing", categories: \[\], values: \[\] \}/u,
    );
    assert.match(reactSource, /\{ name: "EmptyXY", x: \[\], y: \[\] \}/u);
  });

  it("throws CodegenError with exact paths on children, unknown props, invalid chart structure, non-finite values, and trimmed capability", () => {
    const generate = createCodegen(documentCapabilities);

    const withChildren = new CommonContainer("chart", "chart", {
      id: "bad-children",
      style: {
        position: "absolute",
        left: 10,
        top: 10,
        width: 300,
        height: 200,
      },
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A"] },
          series: [{ name: "S", values: [1] }],
        },
      ],
      // @ts-expect-error Exercise invalid placement supplied at runtime.
    }).append(text("unexpected"));
    assert.throws(
      () =>
        generate(deck().append(slide({ id: "s1" }).append(withChildren)), {
          target: "vanilla",
        }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/chart[bad-children]",
    );

    const unknownPropChart = (
      chart as unknown as (
        props: Record<string, unknown>,
      ) => ReturnType<typeof chart>
    )({
      id: "unknown-prop",
      style: {
        position: "absolute",
        left: 10,
        top: 10,
        width: 300,
        height: 200,
      },
      bogus: true,
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A"] },
          series: [{ name: "S", values: [1] }],
        },
      ],
    });
    assert.throws(
      () =>
        generate(deck().append(slide({ id: "s1" }).append(unknownPropChart)), {
          target: "react",
        }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/chart[unknown-prop]@bogus",
    );

    const badAxis = new CommonContainer("chart", "chart", {
      id: "axis-reference",
      axes: { period: { kind: "category" }, amount: { kind: "value" } },
      groups: [
        {
          kind: "line",
          axes: { category: "missing", value: "amount" },
          data: { kind: "shared-categories", categories: ["A"] },
          series: [{ name: "S", values: [1] }],
        },
      ],
    });
    const badAxisDoc = deck().append(slide({ id: "s" }).append(badAxis));
    for (const target of ["react", "vanilla"] as const) {
      assert.throws(
        () => generate(badAxisDoc, { target }),
        (error: unknown) =>
          error instanceof CodegenError &&
          error.diagnostics[0]?.code === "unexpressible-value" &&
          error.diagnostics[0].path.includes("@groups"),
      );
    }

    const nanDoc = deck().append(
      slide({ id: "s1" }).append(
        chart({
          id: "nan-chart",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 300,
            height: 200,
          },
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "B"] },
              series: [{ name: "S", values: [1, Number.NaN] }],
            },
          ],
        }),
      ),
    );
    assert.throws(
      () => generate(nanDoc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/chart[nan-chart]@groups[0].series[0].values[1]",
    );

    const mismatchDoc = deck().append(
      slide({ id: "s1" }).append(
        chart({
          id: "mismatch-chart",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 300,
            height: 200,
          },
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "B"] },
              series: [{ name: "S", values: [1] }],
            },
          ],
        }),
      ),
    );
    assert.throws(
      () => generate(mismatchDoc, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path.startsWith(
          "deck/slide[s1]/chart[mismatch-chart]@groups[0]",
        ),
    );

    const trimmedGenerate = createCodegen(
      documentCapabilities.filter((mod) => mod !== chartCapability),
    );
    assert.throws(
      () =>
        trimmedGenerate(
          deck().append(
            slide({ id: "s1" }).append(
              chart({
                id: "trimmed",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 300,
                  height: 200,
                },
                groups: [
                  {
                    kind: "column",
                    data: { kind: "shared-categories", categories: ["A"] },
                    series: [{ name: "S", values: [1] }],
                  },
                ],
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unsupported-declaration" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/chart[trimmed]",
    );
  });

  it("imports all 6 native-23-absent PowerPoint and WPS fixtures and emits both targets preserving empty, missing, zero, and rebound data", async () => {
    const importPptx = createImporter(documentCapabilities);
    const generate = createCodegen(documentCapabilities);

    for (const file of [
      "23-absent-pp-untouched.pptx",
      "23-absent-pp-filled-cells.pptx",
      "23-absent-wps-untouched.pptx",
      "23-absent-wps-filled-cells.pptx",
    ] as const) {
      const bytes = new Uint8Array(
        readFileSync(
          new URL(`./fixtures/native-23-absent/${file}`, import.meta.url),
        ),
      );
      const pendingImported = importPptx(bytes);
      bytes.fill(0);
      const imported = await pendingImported;

      for (const target of ["vanilla", "react"] as const) {
        const result = generate(imported.document, { target });
        const source = result.files[result.entry];
        assert.equal(typeof source, "string");
        if (typeof source !== "string") continue;
        assert.match(source, /name: "North"/u, `${file} ${target}`);
        assert.match(source, /categories: \[\]/u, `${file} ${target}`);
        assert.match(source, /values: \[\]/u, `${file} ${target}`);
        assert.match(
          source,
          /values: \[null, null, null\]/u,
          `${file} ${target}`,
        );
        assert.match(source, /values: \[0, 0, 0\]/u, `${file} ${target}`);
        assert.match(
          source,
          /name: "Observations",\s*x: \[\],\s*y: \[\]/u,
          `${file} ${target}`,
        );
        assert.match(source, /x: \[null, null, null\]/u, `${file} ${target}`);
        assert.match(source, /x: \[0, 0, 0\]/u, `${file} ${target}`);
      }
    }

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

      for (const target of ["vanilla", "react"] as const) {
        const result = generate(imported.document, { target });
        const source = result.files[result.entry];
        assert.equal(typeof source, "string");
        if (typeof source !== "string") continue;
        assert.match(source, /categories: \["A", "B"\]/u, `${file} ${target}`);
        assert.match(source, /values: \[3, 7\]/u, `${file} ${target}`);
        if (file === "23-absent-pp-filled-range.pptx") {
          assert.match(
            source,
            /categories: \["One", "Two"\]/u,
            `${file} ${target}`,
          );
          assert.match(source, /values: \[2, 5\]/u, `${file} ${target}`);
          assert.match(
            source,
            /name: "Y",\s*x: \[2, 5\],\s*y: \[4, 1\]/u,
            `${file} ${target}`,
          );
        } else {
          assert.match(
            source,
            /name: "Observations",\s*x: \[\],\s*y: \[\]/u,
            `${file} ${target}`,
          );
        }
      }
    }
  });

  it("propagates text gradient, textStroke, and invalid run attribute diagnostics from chart txPr into ImportReport.diagnostics", async () => {
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          chart({
            id: "c1",
            title: { text: "Sales", style: { fontSize: 16 } },
            style: {
              position: "absolute",
              left: 40,
              top: 40,
              width: 400,
              height: 260,
              fontSize: 12,
            },
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "S1", values: [10, 20] }],
              },
            ],
          }),
        ),
      ),
    );
    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const chartXml = strFromU8(archive["ppt/charts/chart1.xml"]!);
    // Inject an invalid @sz="-50" and an unsupported gradient text stroke (<a:ln><a:gradFill>...) on <c:txPr>.
    const gradientStrokeXml =
      '<a:ln w="12700"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill></a:ln>';
    const mutatedChartXml = chartXml
      .replace(/(<c:txPr>[\s\S]*?<a:defRPr[^>]*)\bsz="\d+"/u, '$1sz="-50"')
      .replace(/(<c:txPr>[\s\S]*?<a:defRPr[^>]*>)/u, `$1${gradientStrokeXml}`);
    assert.notEqual(mutatedChartXml, chartXml);
    archive["ppt/charts/chart1.xml"] = strToU8(mutatedChartXml);

    const imported = await createImporter(documentCapabilities)(
      zipSync(archive),
    );
    const strokeDiag = imported.report.diagnostics.find(
      (d) =>
        d.location.part === "ppt/charts/chart1.xml" &&
        d.code === "unsupported-mechanism" &&
        d.mechanismHint === "line:gradFill",
    );
    assert.ok(
      strokeDiag,
      `Expected unsupported-mechanism line:gradFill diagnostic on chart1.xml, got: ${JSON.stringify(imported.report.diagnostics)}`,
    );
    assert.equal(strokeDiag.location.slideIndex, 0);

    const invalidSzDiag = imported.report.diagnostics.find(
      (d) =>
        d.location.part === "ppt/charts/chart1.xml" &&
        d.code === "invalid-xml-value" &&
        d.attributeOrElement === "@sz" &&
        d.rawValue === "-50",
    );
    assert.ok(
      invalidSzDiag,
      `Expected invalid-xml-value @sz diagnostic on chart1.xml, got: ${JSON.stringify(imported.report.diagnostics)}`,
    );
  });

  it("materializes explicit chart defaults for area, bubble, clustered column, of-pie, error bars, and trendlines", async () => {
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "area" }).append(
          chart({
            groups: [
              {
                kind: "area",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "Area", values: [1, 2] }],
              },
            ],
          }),
        ),
        slide({ id: "bubble" }).append(
          chart({
            groups: [
              {
                kind: "bubble",
                data: { kind: "xy" },
                series: [
                  { name: "Bubbles", x: [1, 2], y: [3, 4], size: [5, 6] },
                ],
              },
            ],
          }),
        ),
        slide({ id: "clustered" }).append(
          chart({
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "Columns", values: [1, 2] }],
              },
            ],
          }),
        ),
        slide({ id: "ofpie" }).append(
          chart({
            groups: [
              {
                kind: "pieOfPie",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "Slices", values: [1, 2] }],
              },
            ],
          }),
        ),
        slide({ id: "analysis" }).append(
          chart({
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [
                  {
                    name: "Measured",
                    values: [1, 2],
                    trendlines: [{ type: "linear" }],
                    errorBars: { type: "fixed", value: 1 },
                  },
                ],
              },
            ],
          }),
        ),
      ),
    );
    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const chartXml = (index: number): string =>
      strFromU8(archive[`ppt/charts/chart${index}.xml`]!);

    const area = chartXml(1);
    assert.match(area, /<c:areaChart>[\s\S]*?<c:varyColors val="0"\/>/u);
    assert.match(area, /<c:areaChart>[\s\S]*?<c:grouping val="standard"\/>/u);

    const bubble = chartXml(2);
    assert.match(bubble, /<c:invertIfNegative val="0"\/>/u);
    assert.match(bubble, /<c:bubble3D val="0"\/>/u);
    assert.match(bubble, /<c:bubbleScale val="100"\/>/u);
    assert.match(bubble, /<c:showNegBubbles val="0"\/>/u);
    // Office drops the default sizeRepresents, so an undeclared group omits it.
    assert.doesNotMatch(bubble, /<c:sizeRepresents/u);

    const clustered = chartXml(3);
    // Office drops the clustered default overlap, so an undeclared group omits it.
    assert.doesNotMatch(clustered, /<c:overlap/u);

    const ofPie = chartXml(4);
    // Office omits c:splitType for an automatic split.
    assert.doesNotMatch(ofPie, /<c:splitType/u);

    const analysis = chartXml(5);
    assert.match(analysis, /<c:noEndCap val="0"\/>/u);
    assert.match(analysis, /<c:dispRSqr val="0"\/>/u);
    assert.match(analysis, /<c:dispEq val="0"\/>/u);
  });
});
