/**
 * The single generation-layer exit that produces PPTX bytes.
 *
 * Every positive case goes through the total-function binary contract exactly once here:
 * `resolve -> emit -> validatePptx -> paint -> importPptx -> resolve -> emit -> validatePptx`.
 *
 * The first stage (`resolve` plus `emit`) is the only place where a typed `BuildError` counts as a
 * mutually exclusive rejection. After a PPTX exists, every failure — including a `BuildError` from
 * the import roundtrip — is a positive-contract violation and is reported as a test failure.
 * Failures are bisected down to one case before either is reported, so a single illegal declaration
 * can never mask its valid neighbours.
 */
import {
  BuildError,
  emit,
  importPptx,
  resolve,
  type BuildDiagnostic,
  type CommonNode,
  type EmitOptions,
  type Resolution,
} from "@officedk/pptxdk";
import { paint } from "@officedk/pptxdk/preview";
import { deck } from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";

import type { CaseFragment, GenerationSpec } from "./base-templates.ts";
import { describeError, sameBytes } from "./case-helpers.ts";
import type { VariedSlot } from "./coverage-certifier.ts";
import { generateCoveringArrayPlan } from "./ipog.ts";

export type VerifiedDeck = {
  readonly specId: string;
  readonly document: CommonNode;
};

export type ConfirmedRejection = {
  readonly specId: string;
  readonly declaration: string;
  readonly isolatedCaseCount: number;
  readonly diagnostics: readonly BuildDiagnostic[];
  readonly props: Readonly<Record<string, unknown>>;
  /** The exact property values of the minimal isolated case that was rejected. */
  readonly variedSlots: readonly VariedSlot[];
  readonly summary: string;
};

export type SpecRunStats = {
  readonly specId: string;
  readonly generated: number;
  readonly rejected: number;
  readonly verified: number;
  readonly elapsedMs: number;
};

export type GenerativeOracleResult = {
  readonly verifiedDecks: readonly VerifiedDeck[];
  readonly confirmedRejections: readonly ConfirmedRejection[];
  readonly stats: readonly SpecRunStats[];
};

/** A sanitized stage surface for the perturbation oracle. */
export type OracleStageBindings = {
  resolveStage(document: CommonNode): Promise<Resolution>;
  emitStage(resolution: Resolution, options?: EmitOptions): Promise<Uint8Array>;
  observeStage(resolution: Resolution): Promise<string>;
};

/** Injectable stage adapters so counterexample tests can force one stage to fail. */
export type OracleStages = {
  resolve(document: CommonNode): Promise<Resolution>;
  emit(resolution: Resolution, options?: EmitOptions): Promise<Uint8Array>;
  importPptx(bytes: Uint8Array): ReturnType<typeof importPptx>;
  validatePptx(bytes: Uint8Array): ReturnType<typeof validatePptx>;
  paint(resolution: Resolution): ReturnType<typeof paint>;
};

export function createDefaultOracleStages(): OracleStages {
  return {
    resolve: (document) => resolve(document),
    emit: async (resolution, options) => (await emit(resolution, options)).pptx,
    importPptx: (bytes) => importPptx(bytes),
    validatePptx: (bytes) => validatePptx(bytes),
    paint: (resolution) => paint(resolution),
  };
}

type InitialArtifact = {
  readonly document: CommonNode;
  readonly resolution: Resolution;
  readonly pptx: Uint8Array;
};

type PreparedCase = {
  readonly index: number;
  readonly props: Readonly<Record<string, unknown>>;
  readonly assignments: ReadonlyMap<string, unknown>;
  readonly summary: string;
  /** Isolation cases carry the exact varied slots that produced them. */
  readonly variedSlots?: readonly VariedSlot[];
  /** Rebuilds the declaration nodes for every composition attempt; nodes cannot be reattached. */
  buildFragment(): CaseFragment;
};

type RunMode = "plan" | "isolation";

type RunContext = {
  readonly spec: GenerationSpec;
  readonly ledger: Ledger;
  readonly stages: OracleStages;
  readonly mode: RunMode;
  /** Called once per case after the full positive contract succeeds on a single-case batch. */
  readonly onCaseVerified?: (item: PreparedCase) => void;
  /** Called once per case when an isolated `BuildError` confirms the case is rejected. */
  readonly onCaseRejected?: (item: PreparedCase) => void;
};

class Ledger {
  readonly verifiedDecks: VerifiedDeck[] = [];
  readonly confirmedRejections: ConfirmedRejection[] = [];

  recordVerifiedDeck(specId: string, document: CommonNode): void {
    this.verifiedDecks.push({ specId, document });
  }

  recordConfirmedRejection(entry: ConfirmedRejection): void {
    this.confirmedRejections.push(entry);
  }
}

function diagnosticsText(diagnostics: readonly BuildDiagnostic[]): string {
  return diagnostics
    .map(
      (diagnostic) =>
        `${diagnostic.code} at ${diagnostic.path}: ${diagnostic.message}`,
    )
    .join("; ");
}

function composeBatchDeck(
  spec: GenerationSpec,
  cases: readonly PreparedCase[],
): CommonNode {
  const fragments = cases.map((item) => item.buildFragment());
  const first = fragments[0]!;
  const document = deck(
    spec.singleton ? first.deckProps : { width: 1280, height: 720 },
  );
  for (const fragment of fragments) {
    if (fragment.sections.length > 0) document.append(...fragment.sections);
  }
  for (const fragment of fragments) {
    if (fragment.masters.length > 0) document.append(...fragment.masters);
  }
  for (const fragment of fragments) {
    if (fragment.slides.length > 0) document.append(...fragment.slides);
  }
  return document;
}

function assertValidationClean(
  label: string,
  validation: Awaited<ReturnType<typeof validatePptx>>,
): void {
  if (validation.errors.length > 0) {
    throw new Error(
      `${label} emitted a PPTX that failed validatePptx:\n${validation.errors
        .slice(0, 10)
        .map((error) => `${error.part ?? "?"}: ${error.message}`)
        .join("\n")}`,
    );
  }
}

/**
 * `paint` is allowed to report missing fonts because generated cases deliberately use theme
 * defaults instead of embedding a test font on every node. Any other preview error means a
 * renderable capability crashed inside `paint`, which is a positive-contract failure.
 */
function assertPaintClean(result: Awaited<ReturnType<typeof paint>>): void {
  for (const page of result.pages) {
    for (const error of page.errors) {
      if (error.code === "preview-missing-font") continue;
      throw new Error(
        `paint reported ${error.code} at ${error.path}: ${error.message}`,
      );
    }
  }
}

async function paintProjection(
  resolution: Resolution,
  stages: OracleStages,
): Promise<{ readonly text: string; readonly errors: number }> {
  const { pages } = await stages.paint(resolution);
  const errors = pages.reduce((count, page) => count + page.errors.length, 0);
  return {
    text: JSON.stringify({
      report: resolution.report,
      slides: resolution.slides,
      pages: pages.map((page) => ({
        page: page.page,
        id: page.id,
        errors: page.errors,
        placeholders: page.placeholders,
        nodes: page.nodes,
        layouts: page.layouts,
        svg: page.svg,
      })),
    }),
    errors,
  };
}

/**
 * Stage 1: the only phase whose typed `BuildError` can become a confirmed rejection. It ends as
 * soon as a PPTX exists.
 */
async function emitInitialArtifact(
  stages: OracleStages,
  document: CommonNode,
): Promise<InitialArtifact> {
  const resolution = await stages.resolve(document);
  const pptx = await stages.emit(resolution);
  return { document, resolution, pptx };
}

/**
 * Stage 2: the positive contract after a PPTX exists. Every exception here — including a
 * `BuildError` raised by `resolve(importPptx(...))` — is a fault, never a rejection.
 */
async function verifyPositiveArtifact(
  stages: OracleStages,
  artifact: InitialArtifact,
): Promise<void> {
  const validation = await stages.validatePptx(artifact.pptx);
  assertValidationClean("Initial artifact", validation);
  assertPaintClean(await stages.paint(artifact.resolution));

  const imported = await stages.importPptx(new Uint8Array(artifact.pptx));
  const roundtripResolution = await stages.resolve(imported.document);
  const roundtrip = await stages.emit(roundtripResolution);
  const roundtripValidation = await stages.validatePptx(roundtrip);
  assertValidationClean("Roundtrip artifact", roundtripValidation);
}

function formatCaseFailure(
  item: PreparedCase,
  label: string,
  error: unknown,
): Error {
  return new Error(
    `Generative case failed ${label}: ${item.summary}\n${describeError(error)}`,
    { cause: error },
  );
}

/**
 * Stage-1 classification only. It never validates a PPTX, so a batch that mixes valid and invalid
 * cases cannot force the expensive positive contract onto every valid leaf while it is being
 * bisected. Returns the subset of cases whose isolated composition resolves and emits.
 */
async function classifyPhaseOne(
  context: RunContext,
  cases: readonly PreparedCase[],
): Promise<readonly PreparedCase[]> {
  if (cases.length === 0) return [];
  try {
    const document = composeBatchDeck(context.spec, cases);
    await emitInitialArtifact(context.stages, document);
    return cases;
  } catch (error) {
    if (error instanceof BuildError) {
      if (cases.length === 1) {
        if (context.mode === "isolation") {
          context.ledger.recordConfirmedRejection({
            specId: context.spec.id,
            declaration: context.spec.declaration,
            isolatedCaseCount: 1,
            diagnostics: error.diagnostics,
            props: cases[0]!.props,
            variedSlots: cases[0]!.variedSlots ?? [],
            summary: cases[0]!.summary,
          });
        }
        context.onCaseRejected?.(cases[0]!);
        return [];
      }
      const mid = Math.floor(cases.length / 2);
      const left = await classifyPhaseOne(context, cases.slice(0, mid));
      const right = await classifyPhaseOne(context, cases.slice(mid));
      return [...left, ...right];
    }
    if (cases.length > 1) {
      const mid = Math.floor(cases.length / 2);
      const left = await classifyPhaseOne(context, cases.slice(0, mid));
      const right = await classifyPhaseOne(context, cases.slice(mid));
      return [...left, ...right];
    }
    throw formatCaseFailure(cases[0]!, "during composition", error);
  }
}

/**
 * Stage-2 verification for a group that already passed stage 1. A failure here is always a
 * positive-contract fault; it is bisected to the smallest reproducer and thrown.
 */
async function verifyPassingBatch(
  context: RunContext,
  cases: readonly PreparedCase[],
): Promise<void> {
  if (cases.length === 0) return;
  let artifact: InitialArtifact;
  try {
    const document = composeBatchDeck(context.spec, cases);
    artifact = await emitInitialArtifact(context.stages, document);
  } catch (error) {
    if (cases.length > 1) {
      const mid = Math.floor(cases.length / 2);
      await verifyPassingBatch(context, cases.slice(0, mid));
      await verifyPassingBatch(context, cases.slice(mid));
      return;
    }
    if (error instanceof BuildError) {
      if (context.mode === "isolation") {
        context.ledger.recordConfirmedRejection({
          specId: context.spec.id,
          declaration: context.spec.declaration,
          isolatedCaseCount: 1,
          diagnostics: error.diagnostics,
          props: cases[0]!.props,
          variedSlots: cases[0]!.variedSlots ?? [],
          summary: cases[0]!.summary,
        });
      }
      context.onCaseRejected?.(cases[0]!);
      return;
    }
    throw formatCaseFailure(cases[0]!, "during composition", error);
  }
  try {
    await verifyPositiveArtifact(context.stages, artifact);
  } catch (error) {
    if (cases.length > 1) {
      const mid = Math.floor(cases.length / 2);
      await verifyPassingBatch(context, cases.slice(0, mid));
      await verifyPassingBatch(context, cases.slice(mid));
      return;
    }
    throw formatCaseFailure(cases[0]!, "the positive contract", error);
  }
  context.ledger.recordVerifiedDeck(context.spec.id, artifact.document);
  for (const item of cases) context.onCaseVerified?.(item);
}

function batchSize(spec: GenerationSpec): number {
  if (spec.singleton) return 1;
  if (
    spec.declaration === "slide-master" ||
    spec.declaration === "slide-layout" ||
    spec.declaration === "placeholder"
  ) {
    return 100;
  }
  return 1000;
}

function canonical(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

function valueKey(path: string, value: unknown): string {
  return `${path}\u0000${canonical(value)}`;
}

type ObservationIndex = ReadonlyMap<
  string,
  ReadonlyMap<string, ReadonlySet<number>>
>;

/** Indexes slot assignments of every verified case so isolated candidates can skip proven tuples. */
function buildObservationIndex(
  spec: GenerationSpec,
  assignments: readonly ReadonlyMap<string, unknown>[],
): ObservationIndex {
  const index = new Map<string, Map<string, Set<number>>>();
  for (let caseIndex = 0; caseIndex < assignments.length; caseIndex += 1) {
    const values = assignments[caseIndex]!;
    for (const slot of spec.slots) {
      const value = values.get(slot.path);
      if (value === undefined) continue;
      let byValue = index.get(slot.path);
      if (byValue === undefined) {
        byValue = new Map();
        index.set(slot.path, byValue);
      }
      const key = canonical(value);
      let caseSet = byValue.get(key);
      if (caseSet === undefined) {
        caseSet = new Set();
        byValue.set(key, caseSet);
      }
      caseSet.add(caseIndex);
    }
  }
  return index;
}

function tupleObserved(
  index: ObservationIndex,
  entries: readonly VariedSlot[],
): boolean {
  let candidates: Set<number> | undefined;
  for (const entry of entries) {
    const byValue = index.get(entry.path);
    const caseSet = byValue?.get(canonical(entry.value));
    if (caseSet === undefined) return false;
    if (candidates === undefined) {
      candidates = new Set(caseSet);
      continue;
    }
    const next = new Set<number>();
    for (const value of candidates) {
      if (caseSet.has(value)) next.add(value);
    }
    if (next.size === 0) return false;
    candidates = next;
  }
  return candidates !== undefined && candidates.size > 0;
}

function chooseCombinations<T>(
  values: readonly T[],
  count: number,
): readonly (readonly T[])[] {
  if (count === 0) return [[]];
  const result: T[][] = [];
  const choose = (start: number, picked: T[]): void => {
    if (picked.length === count) {
      result.push([...picked]);
      return;
    }
    for (let index = start; index < values.length; index += 1) {
      picked.push(values[index]!);
      choose(index + 1, picked);
      picked.pop();
    }
  };
  choose(0, []);
  return result;
}

type Candidate = {
  readonly entries: readonly VariedSlot[];
  readonly key: string;
};

/**
 * Every `t`-tuple that occurs inside a rejected IPOG row is retested on its own, with all other
 * slots restored to the base template defaults. Only the resulting isolated rejections may enter
 * the confirmed-rejection ledger; a single row can never paint its valid neighbours as rejected.
 */
function entryKey(entry: VariedSlot): string {
  return valueKey(entry.path, entry.value);
}

function collectIsolatedCandidates(
  spec: GenerationSpec,
  rejectedCases: readonly PreparedCase[],
  verifiedAssignments: readonly ReadonlyMap<string, unknown>[],
  size: number,
  coveredSingletons: ReadonlySet<string>,
): readonly Candidate[] {
  if (size === 0 || size > spec.slots.length) return [];
  const observationIndex = buildObservationIndex(spec, verifiedAssignments);
  const seen = new Set<string>();
  const candidates: Candidate[] = [];
  for (const item of rejectedCases) {
    const entries: VariedSlot[] = [];
    for (const slot of spec.slots) {
      const value = item.assignments.get(slot.path);
      if (value === undefined) continue;
      entries.push({ path: slot.path, value });
    }
    for (const combination of chooseCombinations(entries, size)) {
      if (combination.some((entry) => coveredSingletons.has(entryKey(entry)))) {
        continue;
      }
      if (tupleObserved(observationIndex, combination)) continue;
      const key = [...combination]
        .sort((left, right) => left.path.localeCompare(right.path))
        .map(entryKey)
        .join("\u0000");
      if (seen.has(key)) continue;
      seen.add(key);
      candidates.push({ entries: combination, key });
    }
  }
  return candidates;
}

/**
 * Runs every generated case for the given specs and strength through the binary contract.
 * Cases that fail with a typed `BuildError` during the first resolve/emit are recorded only after
 * an isolated per-tuple retry.
 */
export async function runGenerativeOracle(
  specs: readonly GenerationSpec[],
  strength: number,
  options?: { readonly stages?: OracleStages },
): Promise<GenerativeOracleResult> {
  const stages = options?.stages ?? createDefaultOracleStages();
  const ledger = new Ledger();
  const stats: SpecRunStats[] = [];

  for (const spec of specs) {
    const startedAt = performance.now();
    const plan = generateCoveringArrayPlan(spec.slots, strength);
    const prepared: PreparedCase[] = [];
    const rejectedCases: PreparedCase[] = [];
    const verifiedAssignments: ReadonlyMap<string, unknown>[] = [];
    const rejectedIndexes = new Set<number>();

    for (let rowIndex = 0; rowIndex < plan.rows.length; rowIndex += 1) {
      const row = plan.rows[rowIndex]!;
      const assignments = new Map<string, unknown>();
      for (let column = 0; column < plan.parameters.length; column += 1) {
        const parameter = plan.parameters[column]!;
        assignments.set(parameter.path, parameter.values[row[column]!]);
      }
      let props: Readonly<Record<string, unknown>>;
      try {
        props = spec.propsFor(assignments, rowIndex);
        spec.build(assignments, rowIndex);
      } catch (error) {
        if (!(error instanceof BuildError)) {
          throw new Error(
            `Generative case constructor crashed: ${spec.id} case ${rowIndex}: ${describeError(error)}`,
            { cause: error },
          );
        }
        rejectedIndexes.add(rowIndex);
        rejectedCases.push({
          index: rowIndex,
          props: {},
          assignments,
          summary: `${spec.id} case ${rowIndex}`,
          buildFragment: () => spec.build(assignments, rowIndex),
        });
        continue;
      }
      prepared.push({
        index: rowIndex,
        props,
        assignments,
        summary: `${spec.id} case ${rowIndex}`,
        buildFragment: () => spec.build(assignments, rowIndex),
      });
    }

    const context: RunContext = {
      spec,
      ledger,
      stages,
      mode: "plan",
      onCaseVerified: (item) => {
        verifiedAssignments.push(item.assignments);
      },
      onCaseRejected: (item) => {
        rejectedIndexes.add(item.index);
        rejectedCases.push(item);
      },
    };

    const size = batchSize(spec);
    const passing: PreparedCase[] = [];
    for (let offset = 0; offset < prepared.length; offset += size) {
      passing.push(
        ...(await classifyPhaseOne(
          context,
          prepared.slice(offset, offset + size),
        )),
      );
    }
    for (let offset = 0; offset < passing.length; offset += size) {
      await verifyPassingBatch(context, passing.slice(offset, offset + size));
    }

    // --- Isolated minimal retry for every rejected row --------------------------------------
    // Single-property minima are audited first. A rejected singleton then covers every
    // `t`-tuple that contains it, so the more expensive pairwise isolation below only tests the
    // genuinely multi-property interactions and never re-confirms the same fault thousands of
    // times (which also stays far below the schema validator's finite virtual-FD budget).
    const rejectedSlotKeys = new Set<string>();
    const runIsolation = async (
      candidates: readonly Candidate[],
    ): Promise<void> => {
      const isolationCases: PreparedCase[] = [];
      for (const candidate of candidates) {
        const assignments = new Map<string, unknown>(
          candidate.entries.map((entry) => [entry.path, entry.value]),
        );
        const index = plan.rows.length + isolationCases.length;
        isolationCases.push({
          index,
          props: spec.propsFor(assignments, index),
          assignments,
          summary: `${spec.id} isolated t=${candidate.entries.length} ${candidate.entries
            .map((entry) => `${entry.path}=${JSON.stringify(entry.value)}`)
            .join(", ")}`,
          variedSlots: candidate.entries,
          buildFragment: () => spec.build(assignments, index),
        });
      }
      const isolationContext: RunContext = {
        spec,
        ledger,
        stages,
        mode: "isolation",
        onCaseRejected: (item) => {
          for (const entry of item.variedSlots ?? []) {
            rejectedSlotKeys.add(entryKey(entry));
          }
        },
      };
      const passingIsolation: PreparedCase[] = [];
      for (let offset = 0; offset < isolationCases.length; offset += size) {
        passingIsolation.push(
          ...(await classifyPhaseOne(
            isolationContext,
            isolationCases.slice(offset, offset + size),
          )),
        );
      }
      for (let offset = 0; offset < passingIsolation.length; offset += size) {
        await verifyPassingBatch(
          isolationContext,
          passingIsolation.slice(offset, offset + size),
        );
      }
    };
    if (rejectedCases.length > 0 && strength > 1) {
      const singleCandidates = collectIsolatedCandidates(
        spec,
        rejectedCases,
        verifiedAssignments,
        1,
        rejectedSlotKeys,
      );
      await runIsolation(singleCandidates);
    }
    const width = Math.min(strength, spec.slots.length);
    if (rejectedCases.length > 0 && width > 0) {
      const wideCandidates = collectIsolatedCandidates(
        spec,
        rejectedCases,
        verifiedAssignments,
        width,
        rejectedSlotKeys,
      );
      await runIsolation(wideCandidates);
    }

    stats.push({
      specId: spec.id,
      generated: plan.rows.length,
      rejected: rejectedIndexes.size,
      verified: plan.rows.length - rejectedIndexes.size,
      elapsedMs: performance.now() - startedAt,
    });
  }

  return {
    verifiedDecks: ledger.verifiedDecks,
    confirmedRejections: ledger.confirmedRejections,
    stats,
  };
}

export type BoundaryProbe = {
  readonly id: string;
  readonly declaration: string;
  readonly path: string;
  readonly candidates: readonly unknown[];
  build(value: unknown): CaseFragment;
};

export type BoundaryOracleResult = {
  readonly checked: number;
  readonly rejected: number;
  readonly verified: number;
};

/** Runs every boundary candidate; a typed BuildError during stage 1 is an acceptable rejection. */
export async function runBoundaryOracle(
  probes: readonly BoundaryProbe[],
  options?: { readonly stages?: OracleStages },
): Promise<BoundaryOracleResult> {
  const stages = options?.stages ?? createDefaultOracleStages();
  let checked = 0;
  let rejected = 0;
  let verified = 0;
  for (const probe of probes) {
    for (const candidate of probe.candidates) {
      checked += 1;
      let fragment: CaseFragment;
      try {
        fragment = probe.build(candidate);
      } catch (error) {
        if (error instanceof BuildError) {
          rejected += 1;
          continue;
        }
        throw new Error(
          `Boundary probe ${probe.id} candidate ${JSON.stringify(candidate)} crashed during construction: ${describeError(error)}`,
          { cause: error },
        );
      }
      let document: ReturnType<typeof deck>;
      try {
        document = deck(fragment.deckProps);
        if (fragment.sections.length > 0) document.append(...fragment.sections);
        if (fragment.masters.length > 0) document.append(...fragment.masters);
        if (fragment.slides.length > 0) document.append(...fragment.slides);
      } catch (error) {
        if (error instanceof BuildError) {
          rejected += 1;
          continue;
        }
        throw new Error(
          `Boundary probe ${probe.id} candidate ${JSON.stringify(candidate)} failed during composition: ${describeError(error)}`,
          { cause: error },
        );
      }
      let artifact: InitialArtifact;
      try {
        artifact = await emitInitialArtifact(stages, document);
      } catch (error) {
        if (error instanceof BuildError) {
          rejected += 1;
          continue;
        }
        throw new Error(
          `Boundary probe ${probe.id} candidate ${JSON.stringify(candidate)} crashed during resolve/emit: ${describeError(error)}`,
          { cause: error },
        );
      }
      try {
        await verifyPositiveArtifact(stages, artifact);
        verified += 1;
      } catch (error) {
        throw new Error(
          `Boundary probe ${probe.id} candidate ${JSON.stringify(candidate)} broke the positive contract: ${describeError(error)}`,
          { cause: error },
        );
      }
    }
  }
  return { checked, rejected, verified };
}

/** Runs one authored deck through the complete positive contract with a diagnostic label. */
export async function runPositiveDeck(
  document: CommonNode,
  label: string,
  options?: { readonly stages?: OracleStages },
): Promise<void> {
  const stages = options?.stages ?? createDefaultOracleStages();
  try {
    const artifact = await emitInitialArtifact(stages, document);
    await verifyPositiveArtifact(stages, artifact);
  } catch (error) {
    throw new Error(`Positive deck ${label} failed: ${describeError(error)}`, {
      cause: error,
    });
  }
}

/** Builds the production stage bindings for the perturbation oracle. */
export function createOracleStageBindings(
  stages: OracleStages = createDefaultOracleStages(),
): OracleStageBindings {
  return {
    resolveStage: (document) => stages.resolve(document),
    emitStage: (resolution, options) => stages.emit(resolution, options),
    observeStage: async (resolution) =>
      (await paintProjection(resolution, stages)).text,
  };
}

/** Compares emitted packages without inspecting their business XML. */
export function samePackage(left: Uint8Array, right: Uint8Array): boolean {
  return sameBytes(left, right);
}

/** Summary string for a confirmed rejection, used by diagnostics and the deep-sweep CLI. */
export function rejectionSummary(rejection: ConfirmedRejection): string {
  return `${rejection.summary} -> ${diagnosticsText(rejection.diagnostics)}`;
}
