import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { runExternalFixtureScenarios } from "./acceptance-runner.ts";
import { externalFixtureScenarios } from "./external-fixtures.ts";

describe("External fixture acceptance", () => {
  it("imports every fixture, generates both targets, rebuilds, validates, and proves roundtrip equivalence", async () => {
    const outcome = await runExternalFixtureScenarios(externalFixtureScenarios);
    const importableFixtureCount = externalFixtureScenarios.filter(
      (scenario) => scenario.kind !== "fatal-import",
    ).length;
    assert.equal(outcome.results.length, externalFixtureScenarios.length);
    assert.equal(outcome.importableFixtureCount, importableFixtureCount);
    assert.equal(outcome.typecheckedCaseCount, importableFixtureCount * 2);
    const strict = outcome.results.find(
      (result) => result.scenarioId === "fixture-import-strict-baseline",
    );
    assert.equal(strict?.kind, "fatal-import");
    assert.equal(strict?.imported, undefined);
    assert.equal(strict?.rebuilt, undefined);
    assert.equal(strict?.roundtrip, undefined);
    for (const result of outcome.results) {
      if (result.kind === "importable") {
        assert.ok(result.rebuilt, `${result.scenarioId} rebuilt artifact`);
        assert.ok(result.roundtrip, `${result.scenarioId} roundtrip artifact`);
      }
    }
  }, 180_000);
});
