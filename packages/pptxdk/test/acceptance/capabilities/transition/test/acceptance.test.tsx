import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import {
  runTransitionRejectionScenarios,
  transitionBaselineVariantsScenario,
  transitionPositiveScenario,
  transitionValueVariantsScenario,
} from "./scenarios.ts";

describe("Transition capability acceptance", () => {
  it("runs Transition and Morph dual-author scenarios through the shared runner and verifies resolve-time rejections", async () => {
    const outDir = await mkdtemp(join(tmpdir(), "rp-cap-accept-trans-"));
    try {
      for (const scenario of [
        transitionPositiveScenario,
        transitionBaselineVariantsScenario,
        transitionValueVariantsScenario,
      ]) {
        const { runs } = await runCapabilityScenario(scenario, {
          outputDir: outDir,
        });
        assert.equal(runs.length, 2);
        assert.deepEqual(
          runs.map((run) => run.author),
          ["jsx", "document"],
        );
      }
      await runTransitionRejectionScenarios();
    } finally {
      await rm(outDir, { recursive: true, force: true });
    }
  }, 30_000);
});
