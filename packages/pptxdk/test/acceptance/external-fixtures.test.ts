import assert from "node:assert/strict";

import { describe, it } from "vitest";

import {
  runExternalFixtureScenarios,
  runExternalFixtureScenario,
} from "./acceptance-runner.ts";
import { externalFixtureScenarios } from "./external-fixtures.ts";

describe("External fixture acceptance", () => {
  it("imports every fixture, generates both targets, rebuilds, validates, and proves roundtrip equivalence", async () => {
    const outcome = await runExternalFixtureScenarios(externalFixtureScenarios);
    assert.equal(outcome.results.length, 17);
    assert.equal(outcome.importableFixtureCount, 16);
    assert.equal(outcome.typecheckedCaseCount, 16 * 2);
    const strict = outcome.results.find(
      (result) => result.scenarioId === "fixture-import-strict-baseline",
    );
    assert.equal(strict?.kind, "fatal-import");
    for (const result of outcome.results) {
      if (result.kind === "importable") {
        assert.ok(result.rebuilt, `${result.scenarioId} rebuilt artifact`);
        assert.ok(result.roundtrip, `${result.scenarioId} roundtrip artifact`);
      }
    }
  }, 180_000);

  it("reports a fatal import for the Strict baseline fixture without producing an editable document", async () => {
    const result = await runExternalFixtureScenario(
      externalFixtureScenarios.find(
        (scenario) => scenario.id === "fixture-import-strict-baseline",
      )!,
    );
    assert.equal(result.kind, "fatal-import");
    assert.equal(result.imported, undefined);
    assert.equal(result.rebuilt, undefined);
    assert.equal(result.roundtrip, undefined);
  });
});
