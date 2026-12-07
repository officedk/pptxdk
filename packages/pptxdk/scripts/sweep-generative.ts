/**
 * On-demand deep generative sweep.
 *
 * Supports higher strengths, capability filtering, and fixed or repeated composite seeds. Runs the
 * same public-seam generators and oracle used by the daily gate, against the built `dist/` artifact.
 */
import { parseArgs } from "node:util";

import { officialCapabilityNames } from "@officedk/pptxdk/capabilities";

import {
  buildBoundaryProbes,
  buildGenerationSpecs,
  buildOptionCoverageTargets,
  buildPerturbationProbes,
  opaquePropertyExemptions,
  perturbationDefaultSynonyms,
} from "../test/generative/base-templates.ts";
import { buildCompositeDeck } from "../test/generative/composite-generator.ts";
import { certifyCoverage } from "../test/generative/coverage-certifier.ts";
import {
  createEmitOptionVerifier,
  createOracleStageBindings,
  runBoundaryOracle,
  runGenerativeOracle,
  runPositiveDeck,
  runPublicOptionsOracle,
} from "../test/generative/oracle-runner.ts";
import { runPerturbationOracle } from "../test/generative/perturbation-oracle.ts";
import { extractPublicTypes } from "../test/public-type-extractor/extract-public-types.ts";

function positiveInteger(value: string, option: string): number {
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 1) {
    throw new Error(
      `${option} must be a positive integer, received ${JSON.stringify(value)}.`,
    );
  }
  return parsed;
}

function uint32(value: string): number {
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 0 || parsed > 0xffff_ffff) {
    throw new Error(
      `--seed must be a uint32, received ${JSON.stringify(value)}.`,
    );
  }
  return parsed >>> 0;
}

let replaySeed: number | undefined;
let replayCapability: string | undefined;
let replayStrength = 3;
let replayRequestedCapability: string | undefined;

/** Extracts the failing spec id from an oracle message and records its capability for replay. */
function noteOracleFailure(
  error: unknown,
  specs: readonly { id: string; capability: string }[],
): void {
  const message = error instanceof Error ? error.message : String(error);
  const matched = specs.find(
    (spec) =>
      message.includes(`${spec.id} case `) ||
      message.includes(`${spec.id} isolated `),
  );
  if (matched !== undefined) {
    replayCapability = matched.capability;
  } else if (specs.length > 0) {
    replayCapability = specs[0]!.capability;
  }
}

async function main(): Promise<void> {
  const rawArgs = process.argv.slice(2);
  // pnpm can forward the separating `--` to the script; Node's parseArgs treats it as the end of
  // options, so strip exactly one leading separator before parsing.
  const args = rawArgs[0] === "--" ? rawArgs.slice(1) : rawArgs;
  const { values } = parseArgs({
    args,
    options: {
      strength: { type: "string" },
      capability: { type: "string" },
      seeds: { type: "string" },
      seed: { type: "string" },
    },
    allowPositionals: false,
  });
  const strength = positiveInteger(values.strength ?? "3", "--strength");
  replayStrength = strength;
  const seedCount = positiveInteger(values.seeds ?? "8", "--seeds");
  const singleSeed =
    values.seed === undefined ? undefined : uint32(values.seed);
  if (singleSeed !== undefined && values.seeds !== undefined) {
    throw new Error("--seed and --seeds are mutually exclusive.");
  }

  const requestedCapabilities =
    values.capability === undefined
      ? undefined
      : values.capability
          .split(",")
          .map((entry) => entry.trim())
          .filter((entry) => entry !== "");
  if (requestedCapabilities !== undefined) {
    const invalid = requestedCapabilities.filter(
      (capability) =>
        !(officialCapabilityNames as readonly string[]).includes(capability),
    );
    if (invalid.length > 0) {
      throw new Error(
        `Unknown capability ${invalid.join(", ")}. Expected one of: ${officialCapabilityNames.join(", ")}.`,
      );
    }
    if (requestedCapabilities.length === 0) {
      throw new Error(
        "--capability must contain at least one capability name.",
      );
    }
  }

  replayRequestedCapability = requestedCapabilities?.join(",");
  const selected = new Set(requestedCapabilities ?? []);
  const specs = buildGenerationSpecs().filter(
    (spec) => selected.size === 0 || selected.has(spec.capability),
  );
  if (specs.length === 0) {
    throw new Error(
      "No generation specs match the requested capability filter.",
    );
  }
  const declarations = new Set(specs.map((spec) => spec.declaration));
  const boundaryProbes = buildBoundaryProbes().filter((probe) =>
    declarations.has(probe.declaration),
  );
  const perturbationProbes = buildPerturbationProbes().filter((probe) =>
    declarations.has(probe.declaration),
  );
  const seeds =
    singleSeed === undefined
      ? Array.from({ length: seedCount }, (_, index) => 101 * (index + 1))
      : [singleSeed];

  const started = performance.now();
  const surface = extractPublicTypes();
  let oracle: Awaited<ReturnType<typeof runGenerativeOracle>>;
  try {
    oracle = await runGenerativeOracle(specs, strength);
  } catch (error) {
    noteOracleFailure(error, specs);
    throw error;
  }
  const optionTargets =
    selected.size === 0 ? buildOptionCoverageTargets(surface) : [];
  const optionsOracle =
    selected.size === 0
      ? await runPublicOptionsOracle(surface, { strength, optionTargets })
      : undefined;
  const certificationSurface =
    selected.size === 0
      ? surface
      : {
          declarations: surface.declarations.filter((decl) =>
            declarations.has(decl.kind),
          ),
          options: [],
        };
  const relevantOpaqueExemptions = opaquePropertyExemptions.filter((entry) => {
    if (selected.size === 0) return true;
    return (
      entry.owner.startsWith("decl:") &&
      declarations.has(entry.owner.slice("decl:".length))
    );
  });
  const certificate = await certifyCoverage({
    surface: certificationSurface,
    targets: specs.map((spec) => spec.target),
    optionTargets,
    opaqueExemptions: relevantOpaqueExemptions,
    verifiedDecks: oracle.verifiedDecks,
    optionObservations: optionsOracle?.optionObservations ?? [],
    confirmedRejections: oracle.confirmedRejections,
    confirmedOptionRejections: optionsOracle?.confirmedOptionRejections ?? [],
    verifyEmitOption: createEmitOptionVerifier(),
    strength,
  });
  const boundary = await runBoundaryOracle(boundaryProbes);
  for (const seed of seeds) {
    replaySeed = seed;
    await runPositiveDeck(buildCompositeDeck(seed), `composite seed ${seed}`);
    replaySeed = undefined;
  }
  const probeIds = new Set(perturbationProbes.map((probe) => probe.id));
  const relevantDefaultSynonyms =
    selected.size === 0
      ? perturbationDefaultSynonyms
      : perturbationDefaultSynonyms.filter((entry) =>
          probeIds.has(entry.probeId),
        );
  const perturbation = await runPerturbationOracle(
    perturbationProbes,
    createOracleStageBindings(),
    { defaultSynonyms: relevantDefaultSynonyms },
  );

  console.log(
    JSON.stringify(
      {
        strength,
        capability: requestedCapabilities ?? "all",
        specs: specs.length,
        cases: oracle.stats.reduce((sum, stat) => sum + stat.generated, 0),
        theoreticalTuples: certificate.theoretical,
        observedTuples: certificate.observed,
        rejectedTuples: certificate.rejected,
        missingTuples: certificate.specs.reduce(
          (sum, spec) => sum + spec.missing,
          0,
        ),
        boundaryCases: boundary.checked,
        boundaryRejected: boundary.rejected,
        boundaryVerified: boundary.verified,
        compositeSeeds: seeds,
        perturbationProbes: perturbation.checkedProbes,
        perturbationCandidates: perturbation.checkedCandidates,
        elapsedMs: Math.round(performance.now() - started),
      },
      null,
      2,
    ),
  );
}

try {
  await main();
} catch (error) {
  const message = error instanceof Error ? error.message : String(error);
  console.error(`Generative sweep failed:\n${message}`);
  const replayParts = [`--strength=${replayStrength}`];
  const capability = replayCapability ?? replayRequestedCapability;
  if (capability !== undefined) {
    replayParts.push(`--capability=${capability}`);
  }
  if (replaySeed !== undefined) {
    replayParts.push(`--seed=${replaySeed}`);
  }
  console.error(
    `Reproduce: pnpm --filter @officedk/pptxdk run sweep:generative -- ${replayParts.join(" ")}`,
  );
  process.exitCode = 1;
}
