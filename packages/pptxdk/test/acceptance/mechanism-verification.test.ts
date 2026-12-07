import assert from "node:assert/strict";

import { describe, it } from "vitest";

import type { StageCounters } from "./acceptance-runner.ts";
import {
  productionMechanismVerifications,
  runProductionMechanismVerifications,
} from "./mechanism-verification.ts";

describe("Exhaustive production mechanism verification", () => {
  it("runs dual-author build, single pure-file import roundtrip per scenario, and native assertions for every wired mechanism", async () => {
    const counters: StageCounters = {
      expandJsx: 0,
      buildDocument: 0,
      resolve: 0,
      emit: 0,
      paint: 0,
      import: 0,
      validate: 0,
    };
    const outcome = await runProductionMechanismVerifications({ counters });
    const uniqueScenarios = new Set(
      Object.values(productionMechanismVerifications).map(
        (entry) => entry.scenario,
      ),
    );
    assert.equal(outcome.codegenScenarioCount, uniqueScenarios.size);
    assert.equal(outcome.nodeTypecheckedCaseCount, uniqueScenarios.size * 4);
    assert.ok(outcome.webTypecheckedCaseCount > 0);
    assert.equal(
      outcome.typecheckedCaseCount,
      outcome.nodeTypecheckedCaseCount + outcome.webTypecheckedCaseCount,
    );
    assert.equal(outcome.nodeRelocatedRebuildCount, 34);
    assert.ok(outcome.webRelocatedRebuildCount > 0);
    assert.equal(
      outcome.relocatedRebuildCount,
      outcome.nodeRelocatedRebuildCount + outcome.webRelocatedRebuildCount,
    );
    assert.equal(counters.expandJsx, uniqueScenarios.size);
    assert.equal(counters.buildDocument, uniqueScenarios.size);
    assert.equal(counters.import, uniqueScenarios.size);
    assert.equal(counters.resolve, uniqueScenarios.size * 3);
    assert.equal(counters.emit, uniqueScenarios.size * 3);
    assert.equal(counters.paint, uniqueScenarios.size * 3);
    assert.equal(counters.validate, uniqueScenarios.size * 3);
  }, 180_000);
});
