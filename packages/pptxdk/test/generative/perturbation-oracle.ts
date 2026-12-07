/**
 * Single-property perturbation oracle.
 *
 * Every non-baseline discrete or representative scalar candidate on a public property path must
 * either raise a typed `BuildError` or alter the resolved observation projection or emitted PPTX
 * bytes. There is no single-value swallowing leniency: the sole exception is an explicitly
 * registered `DefaultSynonym`, which is verified at runtime to produce byte-identical emitted
 * output and identical resolved projection compared to genuinely omitting the property.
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
  readonly sharedMasterLayouts?: readonly CommonNode[];
  readonly slides: readonly CommonNode[];
  readonly sections: readonly CommonNode[];
  readonly deckProps: DeckAuthorProps;
  readonly summary: string;
};

export type PerturbationProbe = {
  readonly id: string;
  readonly declaration: string;
  readonly path: string;
  /** Optional shared key identifying probes with identical `base()` fragments for caching. */
  readonly baselineKey?: string;
  readonly candidates: readonly unknown[];
  readonly base: () => PerturbationCase;
  /** Builds a case that genuinely omits `path`, used to verify registered default synonyms. */
  readonly omit?: () => PerturbationCase;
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
  /** Declared default synonyms re-proven byte-identical to omitting the property at runtime. */
  readonly defaultSynonyms: readonly string[];
};

/** One explicitly declared value that must equal omitting the property on a named probe. */
export type DefaultSynonym = {
  readonly probeId: string;
  readonly path: string;
  readonly value: unknown;
};

export class LyingDefaultSynonymError extends Error {
  readonly synonym: DefaultSynonym;

  constructor(synonym: DefaultSynonym, reason: string) {
    super(
      `Default synonym ${synonym.probeId} (${synonym.path}=${JSON.stringify(synonym.value)}) is invalid: ${reason}`,
    );
    this.name = "LyingDefaultSynonymError";
    this.synonym = synonym;
  }
}

export class SilentParameterSwallowingError extends Error {
  readonly failures: readonly PerturbationFailure[];

  constructor(failures: readonly PerturbationFailure[]) {
    super(
      `Silent parameter swallowing detected:\n${failures
        .map(
          (failure) =>
            `- ${failure.probeId} (${failure.declaration} ${failure.path}): ${failure.reason}`,
        )
        .join("\n")}`,
    );
    this.name = "SilentParameterSwallowingError";
    this.failures = failures;
  }
}

type LazyObservation = {
  readonly bytes: Uint8Array;
  getProjection(): Promise<string>;
};

async function observeLazy(
  fragment: PerturbationCase,
  bindings: OracleStageBindings,
): Promise<LazyObservation | { readonly rejected: BuildError }> {
  const document = composeCaseFragment(fragment);
  try {
    const resolution = await bindings.resolveStage(document);
    const bytes = await bindings.emitStage(resolution);
    let cachedProjection: Promise<string> | undefined;
    return {
      bytes,
      getProjection: () => {
        cachedProjection ??= bindings.observeStage(resolution);
        return cachedProjection;
      },
    };
  } catch (error) {
    if (error instanceof BuildError) return { rejected: error };
    throw error;
  }
}

function readValueAtPath(value: unknown, path: string): unknown {
  let current = value;
  let index = 0;
  while (index < path.length) {
    if (typeof current !== "object" || current === null) return undefined;
    if (path[index] === ".") {
      index += 1;
      continue;
    }
    if (path[index] === "[") {
      const end = path.indexOf("]", index);
      if (end === -1) return undefined;
      const key = path.slice(index + 1, end);
      if (!Array.isArray(current)) return undefined;
      current = current[Number(key)];
      index = end + 1;
      continue;
    }
    let end = index;
    while (end < path.length && path[end] !== "." && path[end] !== "[") {
      end += 1;
    }
    const key = path.slice(index, end);
    current = (current as Readonly<Record<string, unknown>>)[key];
    index = end;
  }
  return current;
}

function canonicalValue(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

function synonymKey(probeId: string, path: string, value: unknown): string {
  return `${probeId}\u0000${path}\u0000${canonicalValue(value)}`;
}

/**
 * Runs every single-property perturbation probe without sampling or swallowing leniency.
 *
 * Throws `LyingDefaultSynonymError` if any registered default synonym fails runtime omission
 * equivalence, and `SilentParameterSwallowingError` if any non-synonym candidate neither raises
 * `BuildError` nor alters emitted PPTX bytes or resolved projection.
 */
export async function runPerturbationOracle(
  probes: readonly PerturbationProbe[],
  bindings: OracleStageBindings,
  options?: { readonly defaultSynonyms?: readonly DefaultSynonym[] },
): Promise<PerturbationReport> {
  const failures: PerturbationFailure[] = [];
  const defaultSynonyms = options?.defaultSynonyms ?? [];
  const probesById = new Map(probes.map((probe) => [probe.id, probe]));

  // Cache deterministic baselines per shared baselineKey so probes on the same spec reuse one
  // determinism-checked baseline without repeating full resolve+emit+paint hundreds of times.
  const baselineCache = new Map<string, LazyObservation>();
  const getBaseline = async (
    probe: PerturbationProbe,
  ): Promise<LazyObservation> => {
    const cacheKey = probe.baselineKey ?? probe.id;
    const cached = baselineCache.get(cacheKey);
    if (cached !== undefined) return cached;
    let first: LazyObservation;
    try {
      const observed = await observeLazy(probe.base(), bindings);
      if ("rejected" in observed) {
        throw new Error(
          `Perturbation probe ${probe.id} baseline is rejected: ${describeError(observed.rejected)}`,
        );
      }
      first = observed;
    } catch (error) {
      throw new Error(
        `Perturbation probe ${probe.id} baseline could not be built: ${describeError(error)}`,
        { cause: error },
      );
    }
    // Deterministic emission is a precondition for byte-diff observations.
    const repeat = await observeLazy(probe.base(), bindings);
    if ("rejected" in repeat || !sameBytes(first.bytes, repeat.bytes)) {
      throw new Error(
        `Perturbation probe ${probe.id} baseline emission is not deterministic.`,
      );
    }
    baselineCache.set(cacheKey, first);
    return first;
  };

  // Independently verify every registered default synonym against genuinely omitting `path`.
  const allowedSynonymKeys = new Set<string>();
  for (const synonym of defaultSynonyms) {
    const probe = probesById.get(synonym.probeId);
    if (probe === undefined) {
      throw new LyingDefaultSynonymError(
        synonym,
        "does not match any registered perturbation probe",
      );
    }
    if (probe.path !== synonym.path) {
      throw new LyingDefaultSynonymError(
        synonym,
        `declared path ${JSON.stringify(synonym.path)} does not match probe path ${JSON.stringify(probe.path)}`,
      );
    }
    const omittedFragment = (probe.omit ?? probe.base)();
    if (readValueAtPath(omittedFragment.props, probe.path) !== undefined) {
      throw new LyingDefaultSynonymError(
        synonym,
        `omission baseline still declares ${JSON.stringify(probe.path)}; cannot prove equivalence to omission`,
      );
    }
    const omitted =
      probe.omit === undefined
        ? await getBaseline(probe)
        : await observeLazy(omittedFragment, bindings);
    if ("rejected" in omitted) {
      throw new LyingDefaultSynonymError(
        synonym,
        `omission baseline is rejected with ${describeError(omitted.rejected)}`,
      );
    }
    let explicit: LazyObservation | { readonly rejected: BuildError };
    try {
      explicit = await observeLazy(probe.perturb(synonym.value), bindings);
    } catch (error) {
      if (error instanceof BuildError) {
        explicit = { rejected: error };
      } else {
        throw error;
      }
    }
    if ("rejected" in explicit) {
      throw new LyingDefaultSynonymError(
        synonym,
        `explicit value is rejected with ${describeError(explicit.rejected)}`,
      );
    }
    const bytesMatch = sameBytes(omitted.bytes, explicit.bytes);
    const projectionMatch =
      bytesMatch &&
      (await omitted.getProjection()) === (await explicit.getProjection());
    if (!bytesMatch || !projectionMatch) {
      throw new LyingDefaultSynonymError(
        synonym,
        "explicit value alters Resolution or emitted PPTX bytes compared with omitting the property",
      );
    }
    allowedSynonymKeys.add(
      synonymKey(synonym.probeId, synonym.path, synonym.value),
    );
  }

  const verifiedSynonyms: string[] = [];
  let checkedCandidates = 0;

  for (const probe of probes) {
    const baseline = await getBaseline(probe);
    let changed = 0;
    let rejected = 0;
    const swallowed: unknown[] = [];
    let crashed = false;

    for (const candidate of probe.candidates) {
      checkedCandidates += 1;
      let observed: LazyObservation | { readonly rejected: BuildError };
      try {
        observed = await observeLazy(probe.perturb(candidate), bindings);
      } catch (error) {
        if (error instanceof BuildError) {
          rejected += 1;
          continue;
        }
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
      // Fast path: emitted PPTX bytes already differ, so the parameter definitely took effect.
      if (!sameBytes(baseline.bytes, observed.bytes)) {
        changed += 1;
        continue;
      }
      // Emitted bytes match; check whether resolved observation projection changed before declaring
      // the candidate swallowed.
      if (
        (await baseline.getProjection()) !== (await observed.getProjection())
      ) {
        changed += 1;
        continue;
      }
      swallowed.push(candidate);
    }
    if (crashed) continue;

    const candidatesText = JSON.stringify(probe.candidates);
    if (swallowed.length === 0) {
      if (changed === 0 && rejected === 0) {
        failures.push({
          probeId: probe.id,
          declaration: probe.declaration,
          path: probe.path,
          reason: `neither threw BuildError nor altered Resolution or emitted PPTX across all non-default candidates ${candidatesText}`,
        });
      }
      continue;
    }

    const undeclared = swallowed.filter(
      (candidate) =>
        !allowedSynonymKeys.has(synonymKey(probe.id, probe.path, candidate)),
    );
    if (undeclared.length > 0) {
      failures.push({
        probeId: probe.id,
        declaration: probe.declaration,
        path: probe.path,
        reason: `${undeclared.length} non-default candidate(s) ${undeclared.map((item) => JSON.stringify(item)).join(", ")} neither threw BuildError nor altered Resolution or emitted PPTX and are not registered default synonyms (all candidates ${candidatesText})`,
      });
      continue;
    }
    for (const candidate of swallowed) {
      verifiedSynonyms.push(`${probe.id}=${JSON.stringify(candidate)}`);
    }
  }

  if (failures.length > 0) {
    throw new SilentParameterSwallowingError(failures);
  }
  return {
    checkedProbes: probes.length,
    checkedCandidates,
    defaultSynonyms: verifiedSynonyms,
  };
}
