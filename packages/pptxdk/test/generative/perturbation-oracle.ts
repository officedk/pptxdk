/**
 * Single-property perturbation oracle.
 *
 * A non-default legal value must either raise a typed `BuildError` or change the resolved
 * observation projection or the emitted package bytes. When one candidate is byte-identical to the
 * missing-property baseline, another candidate on the same property path must prove the slot is
 * wired (differential sibling proof). A whole candidate set with no effect is a silent parameter
 * swallowing defect.
 */
import { BuildError, type CommonNode } from "@officedk/pptxdk";
import type { DeckAuthorProps } from "@officedk/pptxdk/vanilla";

import {
  composeCaseFragment,
  describeError,
  sameBytes,
} from "./case-helpers.ts";
import type { OracleStageBindings } from "./oracle-runner.ts";

/** Structural clone of the generation layer's case fragment; keeps this module stage-agnostic. */
export type PerturbationCase = {
  readonly props: Readonly<Record<string, unknown>>;
  readonly masters: readonly CommonNode[];
  readonly slides: readonly CommonNode[];
  readonly sections: readonly CommonNode[];
  readonly deckProps: DeckAuthorProps;
  readonly summary: string;
};

export type PerturbationProbe = {
  readonly id: string;
  readonly declaration: string;
  readonly path: string;
  readonly candidates: readonly unknown[];
  readonly base: () => PerturbationCase;
  readonly perturb: (value: unknown) => PerturbationCase;
};

export type PerturbationFailure = {
  readonly probeId: string;
  readonly declaration: string;
  readonly path: string;
  readonly reason: string;
};

export type PerturbationReport = {
  readonly checkedProbes: number;
  readonly checkedCandidates: number;
  /** Candidates proven idempotent by a sibling value that did change the artifact. */
  readonly idempotentCandidates: readonly string[];
};

export class SilentParameterSwallowingError extends Error {
  readonly failures: readonly PerturbationFailure[];

  constructor(failures: readonly PerturbationFailure[]) {
    super(
      `Silent parameter swallowing detected:\n${failures
        .map(
          (failure) =>
            `- ${failure.declaration} ${failure.path}: ${failure.reason}`,
        )
        .join("\n")}`,
    );
    this.name = "SilentParameterSwallowingError";
    this.failures = failures;
  }
}

type Observation = {
  readonly bytes: Uint8Array;
  readonly projection: string;
};

async function observe(
  fragment: PerturbationCase,
  bindings: OracleStageBindings,
): Promise<Observation | { readonly rejected: BuildError }> {
  const document = composeCaseFragment(fragment);
  try {
    const resolution = await bindings.resolveStage(document);
    const bytes = await bindings.emitStage(resolution);
    const projection = await bindings.observeStage(resolution);
    return { bytes, projection };
  } catch (error) {
    if (error instanceof BuildError) return { rejected: error };
    throw error;
  }
}

/**
 * Runs every probe. Throws `SilentParameterSwallowingError` when a property path has no candidate
 * that rejects or changes the artifact, or when more than one non-default candidate is silently
 * swallowed.
 */
export async function runPerturbationOracle(
  probes: readonly PerturbationProbe[],
  bindings: OracleStageBindings,
): Promise<PerturbationReport> {
  const failures: PerturbationFailure[] = [];
  const idempotentCandidates: string[] = [];
  let checkedCandidates = 0;

  for (const probe of probes) {
    let baseline: Observation;
    try {
      const observed = await observe(probe.base(), bindings);
      if ("rejected" in observed) {
        throw new Error(
          `Perturbation probe ${probe.id} baseline is rejected: ${describeError(observed.rejected)}`,
        );
      }
      baseline = observed;
    } catch (error) {
      throw new Error(
        `Perturbation probe ${probe.id} baseline could not be built: ${describeError(error)}`,
        { cause: error },
      );
    }

    // Deterministic emission is a precondition for byte-diff observations.
    const repeat = await observe(probe.base(), bindings);
    if ("rejected" in repeat || !sameBytes(baseline.bytes, repeat.bytes)) {
      throw new Error(
        `Perturbation probe ${probe.id} baseline emission is not deterministic.`,
      );
    }

    let changed = 0;
    let rejected = 0;
    const swallowed: string[] = [];
    let crashed = false;
    for (const candidate of probe.candidates) {
      checkedCandidates += 1;
      let observed: Observation | { readonly rejected: BuildError };
      try {
        observed = await observe(probe.perturb(candidate), bindings);
      } catch (error) {
        failures.push({
          probeId: probe.id,
          declaration: probe.declaration,
          path: probe.path,
          reason: `candidate ${JSON.stringify(candidate)} crashed with ${describeError(error)} instead of raising BuildError or producing a valid PPTX`,
        });
        crashed = true;
        continue;
      }
      if ("rejected" in observed) {
        rejected += 1;
        continue;
      }
      if (
        !sameBytes(baseline.bytes, observed.bytes) ||
        baseline.projection !== observed.projection
      ) {
        changed += 1;
        continue;
      }
      swallowed.push(JSON.stringify(candidate));
    }
    if (crashed) continue;

    const candidates = JSON.stringify(probe.candidates);
    if (swallowed.length === 0) {
      if (changed === 0 && rejected === 0) {
        failures.push({
          probeId: probe.id,
          declaration: probe.declaration,
          path: probe.path,
          reason: `neither threw BuildError nor altered Resolution or emitted PPTX across all non-default candidates ${candidates}`,
        });
      }
      continue;
    }
    if (swallowed.length === 1 && changed >= 1) {
      idempotentCandidates.push(`${probe.id}=${swallowed[0]}`);
      continue;
    }
    failures.push({
      probeId: probe.id,
      declaration: probe.declaration,
      path: probe.path,
      reason:
        swallowed.length > 1
          ? `${swallowed.length} non-default candidates ${swallowed.join(", ")} neither threw BuildError nor altered Resolution or emitted PPTX (all candidates ${candidates})`
          : `candidate ${swallowed[0]} neither threw BuildError nor altered Resolution or emitted PPTX, and no other candidate on the same slot changed the artifact (all candidates ${candidates})`,
    });
  }

  if (failures.length > 0) {
    throw new SilentParameterSwallowingError(failures);
  }
  return {
    checkedProbes: probes.length,
    checkedCandidates,
    idempotentCandidates,
  };
}
