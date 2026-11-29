import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { validatePptx } from "@pptxdk/validation";
import { createElement, type ReactNode } from "react";
import { describe, it } from "vitest";

import { chartCapability } from "#/capabilities/chart/chart.ts";
import { chart, deck, font, shape, slide } from "#/document/document.ts";
import { slideBackgroundCapability } from "#/document/index.ts";
import { createResolver } from "#/document/stages.ts";
import { emit } from "#/emit/index.ts";
import {
  BuildError,
  type CapabilityModule,
  type CommonNode,
} from "#/kernel/index.ts";

import { runCapabilityScenario } from "../../../../test/acceptance-runner.ts";
import { Chart } from "../../../../test/adapters.ts";
import { paint } from "../../../../test/adapters.ts";
import { Deck, Slide, expandDocument } from "../../../../test/adapters.ts";
import {
  chartAxesAndCompactScenario,
  chartBarColumnVariantsScenario,
  chartComboDualAxesScenario,
  chartDiscreteParityEdgeCasesScenario,
  chartLineAreaParityScenario,
  chartPieDoughnutAndLabelsParityScenario,
  chartPositiveScenario,
  chartRejectionScenario,
  chartScatterParityScenario,
  chartTrendlinesAndErrorBarsParityScenario,
} from "./scenarios.ts";

function previewDocWith(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (document: CommonNode) => {
    const resolution = await resolveWith(document);
    return {
      resolution,
      ...(await emit(resolution)),
      ...(await paint(resolution)),
    };
  };
}

function previewJsxWith(modules: readonly CapabilityModule[]) {
  const resolveWith = createResolver(modules);
  return async (element: ReactNode) => {
    const resolution = await resolveWith(await expandDocument(element));
    return {
      resolution,
      ...(await emit(resolution)),
      ...(await paint(resolution)),
    };
  };
}

describe("Chart capability acceptance", () => {
  it("runs Chart dual-author positive and rejection scenarios through shared runner", async () => {
    const outDir = await mkdtemp(join(tmpdir(), "rp-chart-accept-"));
    try {
      for (const scenario of [
        chartPositiveScenario,
        chartAxesAndCompactScenario,
        chartBarColumnVariantsScenario,
        chartLineAreaParityScenario,
        chartScatterParityScenario,
        chartComboDualAxesScenario,
        chartPieDoughnutAndLabelsParityScenario,
        chartTrendlinesAndErrorBarsParityScenario,
        chartDiscreteParityEdgeCasesScenario,
        chartRejectionScenario,
      ]) {
        const { runs } = await runCapabilityScenario(scenario, {
          outputDir: outDir,
        });
        assert.equal(runs.length, 2);
        assert.deepEqual(
          runs.map((r) => r.author),
          ["jsx", "document"],
        );
      }
    } finally {
      await rm(outDir, { recursive: true, force: true });
    }
  }, 60_000);

  it("enforces [slideBackgroundCapability, chartCapability] trimming across JSX and document entries", async () => {
    const chartFont = font("Jost*", [
      {
        weight: 400,
        data: readFileSync(
          new URL(
            "../../../../test/assets/fonts/Jost-400-Book.ttf",
            import.meta.url,
          ),
        ),
      },
    ]);
    const chartOnlyModules = [
      slideBackgroundCapability,
      chartCapability,
    ] as const;
    const chartTrimmedDoc = previewDocWith(chartOnlyModules);
    const chartTrimmedJsx = previewJsxWith(chartOnlyModules);
    const chartGroup = {
      kind: "column" as const,
      data: { kind: "shared-categories" as const, categories: ["Q1", "Q2"] },
      series: [{ name: "Sales", values: [12, 24] }],
    };
    const chartDocOut = await chartTrimmedDoc(
      deck({ width: 320, height: 200 }).append(
        slide({ id: "chart-trim", background: "#FFFFFF" }).append(
          chart({
            id: "c1",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 280,
              height: 160,
              fontFamily: chartFont,
            },
            groups: [chartGroup],
          }),
        ),
      ),
    );
    const chartJsxOut = await chartTrimmedJsx(
      createElement(
        Deck,
        { width: 320, height: 200 },
        createElement(
          Slide,
          { id: "chart-trim", background: "#FFFFFF" },
          createElement(Chart, {
            id: "c1",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 280,
              height: 160,
              fontFamily: chartFont,
            },
            groups: [chartGroup],
          }),
        ),
      ),
    );
    assert.ok(chartDocOut.pages[0]?.png !== undefined);
    assert.ok(chartJsxOut.pages[0]?.png !== undefined);
    assert.deepEqual((await validatePptx(chartDocOut.pptx)).errors, []);
    assert.deepEqual((await validatePptx(chartJsxOut.pptx)).errors, []);
    await assert.rejects(
      () =>
        chartTrimmedDoc(
          deck({ width: 320, height: 200 }).append(
            slide({ id: "missing-shape" }).append(
              shape({
                id: "s1",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 50,
                  height: 50,
                },
              }),
            ),
          ),
        ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, "missing-capability");
        return true;
      },
    );
  });
});
