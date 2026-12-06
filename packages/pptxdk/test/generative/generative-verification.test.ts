import { describe, expect, it } from "vitest";

import { extractPublicTypes } from "../public-type-extractor/extract-public-types.ts";
import {
  assertAuthoredDeclarationsCovered,
  buildBoundaryProbes,
  buildGenerationSpecs,
  buildPerturbationProbes,
} from "./base-templates.ts";
import { buildCompositeDeck } from "./composite-generator.ts";
import { certifyCoverage } from "./coverage-certifier.ts";
import {
  createOracleStageBindings,
  runBoundaryOracle,
  runGenerativeOracle,
  runPositiveDeck,
  runPublicOptionsOracle,
} from "./oracle-runner.ts";
import { runPerturbationOracle } from "./perturbation-oracle.ts";

const compositeSeeds = [101, 202, 303, 404] as const;

describe("generative public-property verification", () => {
  it("runs the deterministic t=2 matrix and certifies U \\ (O ∪ R) = ∅", async () => {
    const specs = buildGenerationSpecs();
    assertAuthoredDeclarationsCovered(specs);
    const started = performance.now();
    const result = await runGenerativeOracle(specs, 2);
    const certificate = certifyCoverage({
      surface: extractPublicTypes(),
      targets: specs.map((spec) => spec.target),
      verifiedDecks: result.verifiedDecks,
      confirmedRejections: result.confirmedRejections,
      strength: 2,
    });

    const generated = result.stats.reduce(
      (sum, stat) => sum + stat.generated,
      0,
    );
    const rejected = result.stats.reduce((sum, stat) => sum + stat.rejected, 0);
    const verified = result.stats.reduce((sum, stat) => sum + stat.verified, 0);
    const elapsedMs = Math.round(performance.now() - started);
    console.log(
      `[generative] t=2 specs=${specs.length} cases=${generated} |U|=${certificate.theoretical} |O|=${certificate.observed} |R|=${certificate.rejected} verifiedCases=${verified} rejectedCases=${rejected} elapsedMs=${elapsedMs}`,
    );

    expect(generated).toBe(verified + rejected);
    expect(certificate.theoretical).toBeGreaterThan(0);
    expect(certificate.observed).toBeGreaterThan(0);
    expect(certificate.specs.every((spec) => spec.missing === 0)).toBe(true);
    expect(certificate.specs.every((spec) => spec.theoretical > 0)).toBe(true);
    const motionEffects = certificate.specs.find(
      (spec) => spec.specId === "motion-effects",
    );
    expect(motionEffects?.theoretical).toBeGreaterThan(0);
  });

  it("runs the standard numeric, string, template and array boundary probes", async () => {
    const probes = buildBoundaryProbes();
    const result = await runBoundaryOracle(probes);
    console.log(
      `[generative] boundary probes=${probes.length} cases=${result.checked} rejected=${result.rejected} verified=${result.verified}`,
    );
    expect(result.checked).toBeGreaterThan(0);
    expect(result.checked).toBe(result.rejected + result.verified);
    expect(result.verified).toBeGreaterThan(0);
  });

  it("verifies every fixed composite seed through the full binary contract", async () => {
    for (const seed of compositeSeeds) {
      await runPositiveDeck(buildCompositeDeck(seed), `composite seed ${seed}`);
    }
    console.log(`[generative] composite seeds=${compositeSeeds.join(",")}`);
  });

  it("passes the single-property perturbation oracle for every declaration", async () => {
    const probes = buildPerturbationProbes();
    const report = await runPerturbationOracle(
      probes,
      createOracleStageBindings(),
    );
    console.log(
      `[generative] perturbation probes=${report.checkedProbes} candidates=${report.checkedCandidates} idempotentCandidates=${report.idempotentCandidates.length}`,
    );
    expect(report.checkedProbes).toBe(probes.length);
    expect(report.checkedCandidates).toBeGreaterThanOrEqual(probes.length);
  });

  it("verifies every extracted public Options type through its real public entry point", async () => {
    const surface = extractPublicTypes();
    const report = await runPublicOptionsOracle(surface);
    console.log(
      `[generative] public options types=${report.checkedOptionTypes} assertions=${report.checkedAssertions}`,
    );
    expect(report.checkedOptionTypes).toBe(surface.options.length);
    expect(report.checkedOptionTypes).toBe(25);
    expect(report.checkedAssertions).toBeGreaterThan(50);
  });
});
