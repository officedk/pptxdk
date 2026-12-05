import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { textAuthorValueScenario } from "./author-value-scenario.tsx";
import {
  textDualScriptScenario,
  textPositiveScenario,
  textProportionalLineHeightAndSupSubScenario,
  textRejectionScenario,
  textRtlListsAndFillsScenario,
} from "./scenarios.ts";

describe("Text capability acceptance", () => {
  it("runs Text dual-author positive and rejection scenarios through shared runner", async () => {
    const outDir = await mkdtemp(join(tmpdir(), "rp-text-accept-"));
    try {
      for (const scenario of [
        textAuthorValueScenario,
        textPositiveScenario,
        textRtlListsAndFillsScenario,
        textDualScriptScenario,
        textProportionalLineHeightAndSupSubScenario,
        textRejectionScenario,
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
  }, 30_000);
});
