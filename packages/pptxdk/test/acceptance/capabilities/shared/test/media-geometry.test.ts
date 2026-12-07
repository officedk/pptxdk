import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { buildMediaGeometryScenario } from "../media-geometry-scenario.ts";

const mediaGeometryScenarios = [
  buildMediaGeometryScenario("image"),
  buildMediaGeometryScenario("video"),
] as const;

describe("Shared media geometry capability scenarios", () => {
  for (const scenario of mediaGeometryScenarios) {
    it(`verifies dual-author parity, zero preview errors, and native roundtrip for ${scenario.id}`, async () => {
      const execution = await runCapabilityScenario(scenario);
      assert.equal(execution.runs.length, 2);
      assert.deepEqual(
        execution.runs.map((run) => run.author),
        ["jsx", "document"],
      );
      assert.deepEqual(execution.roundtrip.importReport.diagnostics, []);
    }, 60_000);
  }
});
