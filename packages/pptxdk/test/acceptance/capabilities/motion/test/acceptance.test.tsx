import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { motionVariantsScenario, motionPositiveScenario } from "./scenarios.ts";
import { verifyMotionRejections } from "./scenarios.ts";

describe("Motion capability acceptance", () => {
  it("runs Motion dual-author choreography and variant scenarios with resolve-time rejections", async () => {
    const outDir = await mkdtemp(join(tmpdir(), "rp-motion-accept-"));
    try {
      for (const scenario of [motionPositiveScenario, motionVariantsScenario]) {
        const { runs } = await runCapabilityScenario(scenario, {
          outputDir: outDir,
        });
        assert.equal(runs.length, 2);
        assert.deepEqual(
          runs.map((run) => run.author),
          ["jsx", "document"],
        );
      }
      await verifyMotionRejections();
    } finally {
      await rm(outDir, { recursive: true, force: true });
    }
  }, 30_000);
});
