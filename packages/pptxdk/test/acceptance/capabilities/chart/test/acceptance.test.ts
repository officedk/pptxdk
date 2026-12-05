import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { chartEmptyDataScenario } from "./empty-data-scenario.ts";
import { chartImportIntegrityScenario } from "./import-integrity-scenario.ts";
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
import { chartSchemaVocabularyScenario } from "./schema-vocabulary-scenario.ts";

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
        chartSchemaVocabularyScenario,
        chartEmptyDataScenario,
        chartImportIntegrityScenario,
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
  }, 120_000);
});
