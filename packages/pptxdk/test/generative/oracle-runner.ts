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
import { readFileSync } from "node:fs";
import { mkdir, mkdtemp, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import {
  BuildError,
  CapabilityError,
  CodegenError,
  CommonNode,
  PreviewPageRangeError,
  appear,
  breathe,
  build,
  codegen,
  disappear,
  emit,
  fade,
  fillColor,
  font,
  importPptx,
  motionSchedule,
  path,
  preview,
  resolve,
  spin,
  targets,
  type BuildDiagnostic,
  type EmitOptions,
  type Resolution,
} from "@officedk/pptxdk";
import {
  SourceLoadError,
  build as nodeBuild,
  buildFromSource,
  paintPng,
  previewFromSource,
  previewPng,
  resolve as nodeResolve,
  resolveFromSource,
} from "@officedk/pptxdk/node";
import { paint, preview as previewEntry } from "@officedk/pptxdk/preview";
import {
  Deck,
  Shape,
  Slide,
  appendJSX,
  expandDocument,
  expandFragment,
} from "@officedk/pptxdk/react";
import {
  dateTime,
  deck,
  paragraph,
  shape,
  slide,
  slideMaster,
  span,
  text,
  chart,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import React from "react";

import type { PublicTypeSurface } from "../public-type-extractor/extract-public-types.ts";
import type { CaseFragment, GenerationSpec } from "./base-templates.ts";
import {
  composeCaseFragment,
  describeError,
  sameBytes,
} from "./case-helpers.ts";
import {
  deriveOptionSlots,
  type LayoutContext,
  type OptionCoverageTarget,
  type OptionRejection,
  type OptionValueObservation,
  type VariedSlot,
} from "./coverage-certifier.ts";
import { generateCoveringArrayPlan } from "./ipog.ts";

export type VerifiedDeck = {
  readonly specId: string;
  /** Unique authoring ids of the target nodes certified by this batch document. */
  readonly targetIds: readonly string[];
  readonly document: CommonNode;
  /** Rebuilds an independent copy of the verified batch document on every call. */
  readonly createDocument?: () => CommonNode;
};

export type ConfirmedRejection = {
  readonly specId: string;
  readonly declaration: string;
  readonly isolatedCaseCount: number;
  readonly diagnostics: readonly BuildDiagnostic[];
  /** The exact property values of the minimal isolated case that was rejected. */
  readonly variedSlots: readonly VariedSlot[];
  readonly layoutContext?: LayoutContext;
  /** Spec baseline props without `variedSlots`, independently verified to pass `resolve`. */
  readonly contextProps?: Readonly<Record<string, unknown>>;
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
  /** Authoring id of the target node; batch decks carry one unique id per case. */
  readonly targetId?: string;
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
  readonly baselineProps?: Readonly<Record<string, unknown>>;
  /** Called once per case after the full positive contract succeeds on a single-case batch. */
  readonly onCaseVerified?: (item: PreparedCase) => void;
  /** Called once per case when an isolated `BuildError` confirms the case is rejected. */
  readonly onCaseRejected?: (item: PreparedCase) => void;
};

class Ledger {
  readonly verifiedDecks: VerifiedDeck[] = [];
  readonly confirmedRejections: ConfirmedRejection[] = [];

  recordVerifiedDeck(
    specId: string,
    document: CommonNode,
    targetIds: readonly string[],
    createDocument?: () => CommonNode,
  ): void {
    this.verifiedDecks.push({
      specId,
      targetIds,
      document,
      ...(createDocument === undefined ? {} : { createDocument }),
    });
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

const slideScopedDeclarations = new Set([
  "slide",
  "notes",
  "comment",
  "motion-scope",
  "motion-step",
]);

function isPlainSlideWrapper(slideNode: CommonNode): boolean {
  if (slideNode.type !== "slide") return false;
  const keys = Object.keys(slideNode.props);
  return keys.length === 0 || (keys.length === 1 && keys[0] === "id");
}

function canPackSlideChildren(
  spec: GenerationSpec,
  fragments: readonly CaseFragment[],
): boolean {
  if (
    fragments.length <= 1 ||
    spec.singleton ||
    spec.id === "motion-effects" ||
    slideScopedDeclarations.has(spec.declaration)
  ) {
    return false;
  }
  return fragments.every(
    (fragment) =>
      fragment.masters.length === 0 &&
      (fragment.sharedMasterLayouts?.length ?? 0) === 0 &&
      fragment.sections.length === 0 &&
      fragment.slides.length === 1 &&
      isPlainSlideWrapper(fragment.slides[0]!),
  );
}

const SLIDE_PACK_LIMIT = 50;

function composeBatchDeck(
  spec: GenerationSpec,
  cases: readonly PreparedCase[],
): CommonNode {
  const fragments = cases.map((item) => item.buildFragment());
  const first = fragments[0]!;
  const document = deck(
    spec.singleton ? first.deckProps : { width: 1280, height: 720 },
  );
  if (canPackSlideChildren(spec, fragments)) {
    for (
      let offset = 0;
      offset < fragments.length;
      offset += SLIDE_PACK_LIMIT
    ) {
      const slice = fragments.slice(offset, offset + SLIDE_PACK_LIMIT);
      const packedSlide = slide({
        id: `${spec.id}-batch-slide-${offset}`,
      });
      for (const fragment of slice) {
        const wrapper = fragment.slides[0]!;
        for (const child of Array.from(wrapper.children)) {
          if (child instanceof CommonNode) {
            child.remove();
            packedSlide.append(child);
          }
        }
      }
      document.append(packedSlide);
    }
    return document;
  }
  for (const fragment of fragments) {
    if (fragment.sections.length > 0) document.append(...fragment.sections);
  }
  const sharedLayouts: CommonNode[] = [];
  for (const fragment of fragments) {
    if (fragment.masters.length > 0) document.append(...fragment.masters);
    if (
      fragment.sharedMasterLayouts !== undefined &&
      fragment.sharedMasterLayouts.length > 0
    ) {
      sharedLayouts.push(...fragment.sharedMasterLayouts);
    }
  }
  if (sharedLayouts.length > 0) {
    document.append(
      slideMaster({
        id: `${spec.id}-shared-master`,
        name: `Shared Master ${spec.id}`,
        preserve: true,
      }).append(...sharedLayouts),
    );
  }
  const keepSingleBlankSlide =
    fragments.length > 1 &&
    (spec.id === "master-placeholders" || spec.id === "layout-placeholders");
  if (keepSingleBlankSlide) {
    const anchor = fragments.find((fragment) => fragment.slides.length > 0);
    if (anchor !== undefined) document.append(anchor.slides[0]!);
  } else {
    for (const fragment of fragments) {
      if (fragment.slides.length > 0) document.append(...fragment.slides);
    }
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
            variedSlots: cases[0]!.variedSlots ?? [],
            ...(context.spec.target.layoutContext === undefined
              ? {}
              : { layoutContext: context.spec.target.layoutContext }),
            ...(context.baselineProps === undefined
              ? {}
              : { contextProps: context.baselineProps }),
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
  precomputedArtifact?: InitialArtifact,
): Promise<void> {
  if (cases.length === 0) return;
  let artifact: InitialArtifact;
  if (precomputedArtifact !== undefined) {
    artifact = precomputedArtifact;
  } else {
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
            variedSlots: cases[0]!.variedSlots ?? [],
            ...(context.spec.target.layoutContext === undefined
              ? {}
              : { layoutContext: context.spec.target.layoutContext }),
            ...(context.baselineProps === undefined
              ? {}
              : { contextProps: context.baselineProps }),
            summary: cases[0]!.summary,
          });
        }
        context.onCaseRejected?.(cases[0]!);
        return;
      }
      throw formatCaseFailure(cases[0]!, "during composition", error);
    }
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
  context.ledger.recordVerifiedDeck(
    context.spec.id,
    artifact.document,
    cases.flatMap((item) =>
      item.targetId === undefined ? [] : [item.targetId],
    ),
    () => composeBatchDeck(context.spec, cases),
  );
  for (const item of cases) context.onCaseVerified?.(item);
}

/**
 * Fast path for clean chunks: tries stage 1 once and immediately runs stage 2 on the resulting
 * artifact instead of repeating `resolve` + `emit`. Only chunks containing a stage-1 `BuildError`
 * fall back to bisection classification followed by positive-contract verification.
 */
async function executeBatchedCases(
  context: RunContext,
  cases: readonly PreparedCase[],
  chunkSize: number,
): Promise<void> {
  const mixedPassing: PreparedCase[] = [];
  for (let offset = 0; offset < cases.length; offset += chunkSize) {
    const chunk = cases.slice(offset, offset + chunkSize);
    if (chunk.length === 0) continue;
    let artifact: InitialArtifact | undefined;
    try {
      artifact = await emitInitialArtifact(
        context.stages,
        composeBatchDeck(context.spec, chunk),
      );
    } catch (error) {
      if (!(error instanceof BuildError)) {
        if (chunk.length === 1) {
          throw formatCaseFailure(chunk[0]!, "during composition", error);
        }
        const mid = Math.floor(chunk.length / 2);
        mixedPassing.push(
          ...(await classifyPhaseOne(context, chunk.slice(0, mid))),
          ...(await classifyPhaseOne(context, chunk.slice(mid))),
        );
        continue;
      }
      if (chunk.length === 1) {
        if (context.mode === "isolation") {
          context.ledger.recordConfirmedRejection({
            specId: context.spec.id,
            declaration: context.spec.declaration,
            isolatedCaseCount: 1,
            diagnostics: error.diagnostics,
            variedSlots: chunk[0]!.variedSlots ?? [],
            ...(context.spec.target.layoutContext === undefined
              ? {}
              : { layoutContext: context.spec.target.layoutContext }),
            ...(context.baselineProps === undefined
              ? {}
              : { contextProps: context.baselineProps }),
            summary: chunk[0]!.summary,
          });
        }
        context.onCaseRejected?.(chunk[0]!);
        continue;
      }
      const mid = Math.floor(chunk.length / 2);
      mixedPassing.push(
        ...(await classifyPhaseOne(context, chunk.slice(0, mid))),
        ...(await classifyPhaseOne(context, chunk.slice(mid))),
      );
      continue;
    }
    await verifyPassingBatch(context, chunk, artifact);
  }
  for (let offset = 0; offset < mixedPassing.length; offset += chunkSize) {
    await verifyPassingBatch(
      context,
      mixedPassing.slice(offset, offset + chunkSize),
    );
  }
}

function batchSize(spec: GenerationSpec): number {
  if (spec.singleton) return 1;
  if (spec.declaration === "slide-layout") return 500;
  if (
    spec.declaration === "slide-master" ||
    spec.declaration === "placeholder"
  ) {
    return 250;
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

function isCoveredByRejectedSubset(
  combinationKeys: ReadonlySet<string>,
  confirmedRejectedSubsets: readonly (readonly string[])[],
): boolean {
  return confirmedRejectedSubsets.some((subset) =>
    subset.every((key) => combinationKeys.has(key)),
  );
}

function collectIsolatedCandidates(
  spec: GenerationSpec,
  rejectedCases: readonly PreparedCase[],
  verifiedAssignments: readonly ReadonlyMap<string, unknown>[],
  size: number,
  confirmedRejectedSubsets: readonly (readonly string[])[],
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
      const combinationKeys = new Set(combination.map(entryKey));
      if (
        isCoveredByRejectedSubset(combinationKeys, confirmedRejectedSubsets)
      ) {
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
    const baselineProps = spec.propsFor(new Map(), 0);
    const verifiedAssignments: ReadonlyMap<string, unknown>[] = [];
    const confirmedRejectedSubsets: (readonly string[])[] = [];
    const rejectedCases: PreparedCase[] = [];
    const rejectedIndexes = new Set<number>();
    const size = batchSize(spec);
    let totalGenerated = 0;

    // Fast 1-way pre-screen for multi-slot specs: if any single slot value unconditionally fails
    // `resolve` on the baseline (e.g. an always-invalid enum member), running IPOG over the
    // surviving clean values first prevents those few invalid values from poisoning 80%+ of IPOG
    // rows and forcing tens of thousands of isolated pair retries. Any cross-slot rescue among
    // failing 1-way values (such as `mode: "stagger"` + `each: 100`) is detected immediately and
    // routed through the full IPOG matrix.
    const cleanSlots: { readonly path: string; readonly values: unknown[] }[] =
      [];
    const failingOneWay: {
      readonly path: string;
      readonly value: unknown;
      readonly diagnostics: readonly BuildDiagnostic[];
    }[] = [];
    if (spec.slots.length > strength) {
      for (const slot of spec.slots) {
        const cleanValues: unknown[] = [];
        for (const value of slot.values) {
          const assignments = new Map<string, unknown>([[slot.path, value]]);
          try {
            const probeCase: PreparedCase = {
              index: -1,
              props: spec.propsFor(assignments, 0),
              assignments,
              summary: `${spec.id} screen ${slot.path}=${JSON.stringify(value)}`,
              buildFragment: () => spec.build(assignments, 0),
            };
            await stages.resolve(composeBatchDeck(spec, [probeCase]));
            cleanValues.push(value);
          } catch (error) {
            if (error instanceof BuildError) {
              failingOneWay.push({
                path: slot.path,
                value,
                diagnostics: error.diagnostics,
              });
            } else {
              // Non-BuildError crashes will be surfaced cleanly by the main oracle run below.
              cleanValues.push(value);
            }
          }
        }
        if (cleanValues.length > 0) {
          cleanSlots.push({ path: slot.path, values: cleanValues });
        }
      }
    }

    // Check whether any pair of failing 1-way values from different slots rescues each other
    // (e.g. `motion-scope` `mode: "stagger"` + `each: 100`).
    let hasCrossSlotRescue = false;
    if (failingOneWay.length >= 2) {
      const byPath = new Map<string, unknown[]>();
      for (const entry of failingOneWay) {
        const bucket = byPath.get(entry.path) ?? [];
        bucket.push(entry.value);
        byPath.set(entry.path, bucket);
      }
      const paths = [...byPath.keys()];
      if (paths.length >= 2) {
        outer: for (let i = 0; i < paths.length; i += 1) {
          for (let j = i + 1; j < paths.length; j += 1) {
            for (const leftVal of byPath.get(paths[i]!)!) {
              for (const rightVal of byPath.get(paths[j]!)!) {
                const assignments = new Map<string, unknown>([
                  [paths[i]!, leftVal],
                  [paths[j]!, rightVal],
                ]);
                try {
                  const probeCase: PreparedCase = {
                    index: -1,
                    props: spec.propsFor(assignments, 0),
                    assignments,
                    summary: `${spec.id} rescue`,
                    buildFragment: () => spec.build(assignments, 0),
                  };
                  await stages.resolve(composeBatchDeck(spec, [probeCase]));
                  hasCrossSlotRescue = true;
                  break outer;
                } catch {
                  // Still rejected; continue checking other cross-slot pairs.
                }
              }
            }
          }
        }
      }
    }

    const useScreenedPlan =
      failingOneWay.length > 0 && !hasCrossSlotRescue && cleanSlots.length > 0;
    const planSlots = useScreenedPlan ? cleanSlots : spec.slots;
    const plan = generateCoveringArrayPlan(planSlots, strength);
    totalGenerated = plan.rows.length;

    const prepared: PreparedCase[] = [];
    for (let rowIndex = 0; rowIndex < plan.rows.length; rowIndex += 1) {
      const row = plan.rows[rowIndex]!;
      const assignments = new Map<string, unknown>();
      for (let column = 0; column < plan.parameters.length; column += 1) {
        const parameter = plan.parameters[column]!;
        assignments.set(parameter.path, parameter.values[row[column]!]);
      }
      let props: Readonly<Record<string, unknown>>;
      let targetId: string | undefined;
      try {
        props = spec.propsFor(assignments, rowIndex);
        targetId = spec.build(assignments, rowIndex).targetId;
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
        ...(targetId === undefined ? {} : { targetId }),
        buildFragment: () => spec.build(assignments, rowIndex),
      });
    }

    const context: RunContext = {
      spec,
      ledger,
      stages,
      mode: "plan",
      baselineProps,
      onCaseVerified: (item) => {
        verifiedAssignments.push(item.assignments);
      },
      onCaseRejected: (item) => {
        rejectedIndexes.add(item.index);
        rejectedCases.push(item);
      },
    };

    await executeBatchedCases(context, prepared, size);

    // --- Isolated minimal retry for every rejected row & screened 1-way rejection -----------
    let nextIsolationIndex = plan.rows.length;
    const runIsolation = async (
      candidates: readonly Candidate[],
    ): Promise<void> => {
      const isolationCases: PreparedCase[] = [];
      for (const candidate of candidates) {
        const assignments = new Map<string, unknown>(
          candidate.entries.map((entry) => [entry.path, entry.value]),
        );
        const index = nextIsolationIndex;
        nextIsolationIndex += 1;
        const summary = `${spec.id} isolated t=${candidate.entries.length} ${candidate.entries
          .map((entry) => `${entry.path}=${JSON.stringify(entry.value)}`)
          .join(", ")}`;
        let props: Readonly<Record<string, unknown>>;
        try {
          props = spec.propsFor(assignments, index);
        } catch (error) {
          if (error instanceof BuildError) {
            ledger.recordConfirmedRejection({
              specId: spec.id,
              declaration: spec.declaration,
              isolatedCaseCount: 1,
              diagnostics: error.diagnostics,
              variedSlots: candidate.entries,
              ...(spec.target.layoutContext === undefined
                ? {}
                : { layoutContext: spec.target.layoutContext }),
              contextProps: baselineProps,
              summary,
            });
            const keys = candidate.entries.map(entryKey).sort();
            if (keys.length > 0) confirmedRejectedSubsets.push(keys);
            continue;
          }
          throw new Error(
            `Isolated case constructor crashed: ${summary}: ${describeError(error)}`,
            { cause: error },
          );
        }
        const targetId = spec.build(assignments, index).targetId;
        isolationCases.push({
          index,
          props,
          assignments,
          summary,
          ...(targetId === undefined ? {} : { targetId }),
          variedSlots: candidate.entries,
          buildFragment: () => spec.build(assignments, index),
        });
      }
      const isolationContext: RunContext = {
        spec,
        ledger,
        stages,
        mode: "isolation",
        baselineProps,
        onCaseVerified: (item) => {
          verifiedAssignments.push(item.assignments);
        },
        onCaseRejected: (item) => {
          const keys = (item.variedSlots ?? []).map(entryKey).sort();
          if (keys.length > 0) {
            confirmedRejectedSubsets.push(keys);
          }
        },
      };
      await executeBatchedCases(isolationContext, isolationCases, size);
    };

    if (useScreenedPlan && failingOneWay.length > 0) {
      totalGenerated += failingOneWay.length;
      const screenedCandidates: Candidate[] = failingOneWay.map((entry) => ({
        entries: [{ path: entry.path, value: entry.value }],
        key: valueKey(entry.path, entry.value),
      }));
      const beforeRejections = ledger.confirmedRejections.length;
      await runIsolation(screenedCandidates);
      const newlyRejected =
        ledger.confirmedRejections.length - beforeRejections;
      for (let idx = 0; idx < newlyRejected; idx += 1) {
        rejectedIndexes.add(plan.rows.length + idx);
      }
    }

    const width = Math.min(strength, spec.slots.length);
    if (rejectedCases.length > 0 && width > 0) {
      for (let currentSize = 1; currentSize <= width; currentSize += 1) {
        const candidates = collectIsolatedCandidates(
          spec,
          rejectedCases,
          verifiedAssignments,
          currentSize,
          confirmedRejectedSubsets,
        );
        if (candidates.length > 0) {
          await runIsolation(candidates);
        }
      }
    }

    stats.push({
      specId: spec.id,
      generated: totalGenerated,
      rejected: rejectedIndexes.size,
      verified: totalGenerated - rejectedIndexes.size,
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
      let document: CommonNode;
      try {
        document = composeCaseFragment(fragment);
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

function resolvedMotionProjection(resolution: Resolution): string {
  const slides = resolution.slides
    .map((resolvedSlide, index) => {
      const schedule = motionSchedule(resolvedSlide);
      if (schedule === undefined) return undefined;
      return {
        slideIndex: index,
        steps: schedule.steps.map((step) => ({
          trigger: step.trigger,
          number: step.number,
          cues: step.cues.map((cue) => ({
            name: cue.name,
            point: cue.point,
            at: cue.at,
          })),
          scopes: step.scopes.map((scope) => ({
            mode: scope.mode,
            delayMs: scope.delayMs,
            eachMs: scope.eachMs,
            start: scope.start,
            end: scope.end,
          })),
          dependencies: step.dependencies.map((dep) => dep.kind),
        })),
      };
    })
    .filter((entry) => entry !== undefined);
  return slides.length === 0 ? "" : `\nMOTION:${JSON.stringify(slides)}`;
}

/** Builds the production stage bindings for the perturbation oracle. */
export function createOracleStageBindings(
  stages: OracleStages = createDefaultOracleStages(),
): OracleStageBindings {
  return {
    resolveStage: (document) => stages.resolve(document),
    emitStage: (resolution, options) => stages.emit(resolution, options),
    observeStage: async (resolution) =>
      `${(await paintProjection(resolution, stages)).text}${resolvedMotionProjection(resolution)}`,
  };
}

/**
 * Provides the sanctioned PPTX-exit option verifier for `certifyCoverage` so the certifier can
 * audit `EmitOptions` / `BuildOptions` rejection certificates without producing PPTX bytes itself.
 */
export function createEmitOptionVerifier(): (
  optionKey: string,
  optionBag: Readonly<Record<string, unknown>>,
) => Promise<void> {
  let baseResolution: Resolution | undefined;
  return async (optionKey, optionBag) => {
    const minimal = buildEmptyOptionsDeck();
    switch (optionKey) {
      case "root:EmitOptions":
        baseResolution ??= await resolve(minimal);
        await emit(baseResolution, optionBag as never);
        return;
      case "root:BuildOptions":
        await build(minimal, optionBag as never);
        return;
      case "node:NodeBuildOptions":
      case "node:BuildFromSourceOptions":
        await nodeBuild(minimal, {
          useSystemFonts: false,
          target: targets.transitional,
          ...optionBag,
        } as never);
        return;
      default:
        throw new Error(`Unsupported emit-option verifier key ${optionKey}.`);
    }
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

export type PublicOptionsOracleResult = {
  readonly checkedOptionTypes: number;
  readonly checkedAssertions: number;
  readonly optionObservations: readonly OptionValueObservation[];
  readonly confirmedOptionRejections: readonly OptionRejection[];
};

function buildEmptyOptionsDeck(): CommonNode {
  return deck({ width: 1280, height: 720 }).append(
    slide({ id: "options-empty-slide" }),
  );
}

/** One public `*Options` bag invocation registered for the `t`-way public options oracle. */
export type OptionBagInvocation = (
  bag: Readonly<Record<string, unknown>>,
) => Promise<void>;

/**
 * Dispatches one public `*Options` bag to its registered SDK invocation. An unknown key throws
 * instead of silently counting the bag as observed coverage without invoking the SDK.
 */
export async function invokeRegisteredOptionBag(
  invocations: Readonly<Record<string, OptionBagInvocation>>,
  optionKey: string,
  bag: Readonly<Record<string, unknown>>,
): Promise<void> {
  const invoke = invocations[optionKey];
  if (invoke === undefined) {
    throw new Error(
      `No public option-bag invocation registered for ${JSON.stringify(optionKey)}.`,
    );
  }
  await invoke(bag);
}

/**
 * Finds the smallest subset of `variedSlots` (1-way, then 2-way, up to `strength`) that still
 * raises `BuildError`, so a rejection is attributed to the slots that actually caused it even when
 * the failing slot sits at a column index beyond `strength`.
 */
export async function isolateMinimalRejection(
  variedSlots: readonly VariedSlot[],
  strength: number,
  invoke: (subset: readonly VariedSlot[]) => Promise<void>,
): Promise<readonly VariedSlot[]> {
  const limit = Math.min(strength, variedSlots.length);
  for (let size = 1; size <= limit; size += 1) {
    for (const subset of chooseCombinations(variedSlots, size)) {
      try {
        await invoke(subset);
      } catch (error) {
        if (error instanceof BuildError) return subset;
        throw error;
      }
    }
  }
  return variedSlots;
}

function setOptionPath(
  target: Record<string, unknown>,
  path: string,
  value: unknown,
): void {
  const parts: { readonly key: string; readonly arrayIndex: boolean }[] = [];
  let current = "";
  for (let index = 0; index < path.length; index += 1) {
    const ch = path[index]!;
    if (ch === ".") {
      if (current !== "") parts.push({ key: current, arrayIndex: false });
      current = "";
    } else if (ch === "[") {
      if (current !== "") parts.push({ key: current, arrayIndex: false });
      current = "";
      const end = path.indexOf("]", index);
      parts.push({ key: path.slice(index + 1, end), arrayIndex: true });
      index = end;
    } else {
      current += ch;
    }
  }
  if (current !== "") parts.push({ key: current, arrayIndex: false });

  let cursor: Record<string, unknown> | unknown[] = target;
  for (let index = 0; index < parts.length; index += 1) {
    const part = parts[index]!;
    const last = index === parts.length - 1;
    if (part.arrayIndex) {
      const pos = Number(part.key);
      if (last) {
        (cursor as unknown[])[pos] = value;
        return;
      }
      let next = (cursor as unknown[])[pos];
      if (typeof next !== "object" || next === null) {
        next = parts[index + 1]?.arrayIndex ? [] : {};
        (cursor as unknown[])[pos] = next;
      }
      cursor = next as Record<string, unknown> | unknown[];
      continue;
    }
    if (last) {
      (cursor as Record<string, unknown>)[part.key] = value;
      return;
    }
    let next = (cursor as Record<string, unknown>)[part.key];
    if (typeof next !== "object" || next === null) {
      next = parts[index + 1]?.arrayIndex ? [] : {};
      (cursor as Record<string, unknown>)[part.key] = next;
    }
    cursor = next as Record<string, unknown> | unknown[];
  }
}

const packageRootDir = fileURLToPath(new URL("../../", import.meta.url));

function buildTwoSlideOptionsDeck(): CommonNode {
  return deck({ width: 1280, height: 720 }).append(
    slide({ id: "options-slide-1" }).append(
      shape({
        id: "options-shape-1",
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 240,
          height: 120,
          background: "#2563EB",
        },
      }),
    ),
    slide({ id: "options-slide-2" }).append(
      shape({
        id: "options-shape-2",
        style: {
          position: "absolute",
          left: 60,
          top: 60,
          width: 240,
          height: 120,
          background: "#059669",
        },
      }),
    ),
  );
}

function buildDateTimeOptionsDeck(): CommonNode {
  return deck({ width: 1280, height: 720 }).append(
    slide({ id: "options-date-slide" }).append(
      text(undefined, {
        id: "options-date-text",
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 320,
          height: 60,
        },
      }).append(
        paragraph(undefined, { id: "options-date-p" }).append(
          dateTime({ id: "options-date-field", format: "datetime1" }),
        ),
      ),
    ),
  );
}

function buildShapeEffectDeck(
  effectProps: Readonly<Record<string, unknown>>,
): CommonNode {
  return deck({ width: 1280, height: 720 }).append(
    slide({ id: "options-effect-slide" }).append(
      shape({
        id: "options-effect-shape",
        ...effectProps,
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 200,
          height: 100,
          background: "#2563EB",
        },
      } as never),
    ),
  );
}

async function emitShapeEffectBytes(
  effectProps: Readonly<Record<string, unknown>>,
): Promise<Uint8Array> {
  const resolution = await resolve(buildShapeEffectDeck(effectProps));
  const emitted = await emit(resolution);
  assertValidationClean(
    "Options effect artifact",
    await validatePptx(emitted.pptx),
  );
  return emitted.pptx;
}

async function createTempSourceEntry(): Promise<{
  readonly root: string;
  readonly entryPath: string;
}> {
  const root = await mkdtemp(join(tmpdir(), "pptxdk-options-oracle-"));
  const nodeModules = join(root, "node_modules");
  await mkdir(join(nodeModules, "@officedk"), { recursive: true });
  await symlink(packageRootDir, join(nodeModules, "@officedk/pptxdk"), "dir");
  await symlink(
    join(packageRootDir, "node_modules/react"),
    join(nodeModules, "react"),
    "dir",
  );
  const entryPath = join(root, "options-deck.tsx");
  await writeFile(
    entryPath,
    [
      'import { Deck, Shape, Slide } from "@officedk/pptxdk/react";',
      "export default function DefaultOptionsDeck() {",
      "  return (",
      "    <Deck width={320} height={180}>",
      '      <Slide id="src-slide-1">',
      '        <Shape id="src-shape-1" style={{ position: "absolute", left: 20, top: 20, width: 120, height: 60, background: "#2563EB" }} />',
      "      </Slide>",
      '      <Slide id="src-slide-2">',
      '        <Shape id="src-shape-2" style={{ position: "absolute", left: 20, top: 20, width: 120, height: 60, background: "#059669" }} />',
      "      </Slide>",
      "    </Deck>",
      "  );",
      "}",
      "export const NamedOptionsDeck = (",
      "  <Deck width={320} height={180}>",
      '    <Slide id="named-slide">',
      '      <Shape id="named-shape" style={{ position: "absolute", left: 16, top: 16, width: 100, height: 50, background: "#D97706" }} />',
      "    </Slide>",
      "  </Deck>",
      ");",
      "export const EmptyOptionsDeck = (",
      "  <Deck width={320} height={180}>",
      '    <Slide id="empty-src-slide" />',
      "  </Deck>",
      ");",
      "",
    ].join("\n"),
  );
  return { root, entryPath };
}

/**
 * Routes every extracted public `*Options` type to its real public entry point inside this single
 * generation-layer output exit, exercises the full `t`-way covering array over every discrete
 * option slot for post-run coverage certification, and strictly asserts observable option behavior
 * and typed rejections.
 */
export async function runPublicOptionsOracle(
  surface: PublicTypeSurface,
  options?: {
    readonly strength?: number;
    readonly optionTargets?: readonly OptionCoverageTarget[];
  },
): Promise<PublicOptionsOracleResult> {
  const strength = options?.strength ?? 2;
  const optionTargets =
    options?.optionTargets ??
    surface.options.map((option) => ({
      specId: `option:${option.module}:${option.typeName}`,
      module: option.module,
      typeName: option.typeName,
    }));
  const optionObservations: OptionValueObservation[] = [];
  const confirmedOptionRejections: OptionRejection[] = [];
  let checkedAssertions = 0;
  const assertCheck = (condition: boolean, message: string): void => {
    checkedAssertions += 1;
    if (!condition) {
      throw new Error(`Public options oracle failed: ${message}`);
    }
  };
  const assertRejects = async (
    label: string,
    run: () => unknown,
    predicate: (error: unknown) => boolean,
  ): Promise<void> => {
    checkedAssertions += 1;
    let caught: unknown;
    let threw = false;
    try {
      await run();
    } catch (error) {
      threw = true;
      caught = error;
    }
    if (!threw) {
      throw new Error(
        `Public options oracle expected ${label} to reject, but it succeeded.`,
      );
    }
    if (!predicate(caught)) {
      throw new Error(
        `Public options oracle got unexpected error for ${label}: ${describeError(caught)}`,
        { cause: caught },
      );
    }
  };

  const abortReason = new Error("public-options-oracle-abort");
  const aborted = AbortSignal.abort(abortReason);
  const isAbortReason = (error: unknown): boolean => error === abortReason;

  const baseDocument = buildTwoSlideOptionsDeck();
  const baseResolution = await resolve(baseDocument);
  const baseEmitted = await emit(baseResolution);
  assertValidationClean(
    "Options base artifact",
    await validatePptx(baseEmitted.pptx),
  );

  const sourceWorkspace = await createTempSourceEntry();
  try {
    const handlers: Readonly<Record<string, () => Promise<void>>> = {
      "root:ResolveOptions": async () => {
        const early = await resolve(buildDateTimeOptionsDeck(), {
          referenceDate: new Date("2025-01-15T12:00:00Z"),
        });
        const late = await resolve(buildDateTimeOptionsDeck(), {
          referenceDate: new Date("2026-08-20T12:00:00Z"),
        });
        assertCheck(
          early.slide("options-date-slide").get("options-date-text").text !==
            late.slide("options-date-slide").get("options-date-text").text,
          "ResolveOptions.referenceDate must alter resolved dateTime output",
        );
        await assertRejects(
          "resolve(capabilities: [])",
          () => resolve(buildTwoSlideOptionsDeck(), { capabilities: [] }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "resolve(signal: aborted)",
          () => resolve(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "root:EmitOptions": async () => {
        const transitional = await emit(baseResolution, {
          embedFonts: "subset",
          target: targets.transitional,
        });
        const baselineOnly = await emit(baseResolution, {
          embedFonts: "full",
          target: targets.baselineOnly,
        });
        assertValidationClean(
          "EmitOptions transitional",
          await validatePptx(transitional.pptx),
        );
        assertValidationClean(
          "EmitOptions baselineOnly",
          await validatePptx(baselineOnly.pptx),
        );
        assertCheck(
          transitional.pptx.byteLength > 0 && baselineOnly.pptx.byteLength > 0,
          "EmitOptions must produce non-empty PPTX archives",
        );
        await assertRejects(
          "emit(unsupported embedFonts)",
          () => emit(baseResolution, { embedFonts: "none" as never }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "emit(invalid target)",
          () => emit(baseResolution, { target: "invalid-target" as never }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "emit(signal: aborted)",
          () => emit(baseResolution, { signal: aborted }),
          isAbortReason,
        );
      },

      "root:BuildOptions": async () => {
        const built = await build(buildTwoSlideOptionsDeck(), {
          embedFonts: "subset",
          target: targets.transitional,
        });
        assertValidationClean("BuildOptions", await validatePptx(built.pptx));
        assertCheck(
          built.report.slides.length === 2,
          "BuildOptions must preserve both slides in the build report",
        );
        await assertRejects(
          "build(capabilities: [])",
          () => build(buildTwoSlideOptionsDeck(), { capabilities: [] }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "build(signal: aborted)",
          () => build(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "root:PreviewOptions": async () => {
        const firstPage = await preview(buildTwoSlideOptionsDeck(), {
          pages: [1],
        });
        const secondPage = await preview(buildTwoSlideOptionsDeck(), {
          pages: [2],
        });
        assertCheck(
          firstPage.pages.length === 1 &&
            firstPage.pages[0]?.id === "options-slide-1",
          "root preview pages:[1] must render only slide 1",
        );
        assertCheck(
          secondPage.pages.length === 1 &&
            secondPage.pages[0]?.id === "options-slide-2" &&
            firstPage.pages[0]?.svg !== secondPage.pages[0]?.svg,
          "root preview pages:[2] must render distinct slide 2 SVG",
        );
        await assertRejects(
          "root preview(pages: [0])",
          () => preview(buildTwoSlideOptionsDeck(), { pages: [0] }),
          (error) => error instanceof RangeError,
        );
        await assertRejects(
          "root preview(capabilities: [])",
          () => preview(buildTwoSlideOptionsDeck(), { capabilities: [] }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "root preview(signal: aborted)",
          () => preview(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "root:CodegenOptions": async () => {
        const reactNode = codegen(buildTwoSlideOptionsDeck(), {
          target: "react",
          runtime: "node",
        });
        const vanillaWeb = codegen(buildTwoSlideOptionsDeck(), {
          target: "vanilla",
          runtime: "web",
        });
        assertCheck(
          JSON.stringify(reactNode.files) !== JSON.stringify(vanillaWeb.files),
          "CodegenOptions target/runtime perturbations must alter generated files",
        );
        await assertRejects(
          "codegen(invalid target)",
          () =>
            codegen(buildTwoSlideOptionsDeck(), {
              target: "invalid" as never,
            }),
          (error) => error instanceof CodegenError,
        );
        await assertRejects(
          "codegen(invalid runtime)",
          () =>
            codegen(buildTwoSlideOptionsDeck(), {
              target: "vanilla",
              runtime: "browser" as never,
            }),
          (error) => error instanceof CodegenError,
        );
      },

      "root:ImportOptions": async () => {
        const imported = await importPptx(new Uint8Array(baseEmitted.pptx), {});
        assertCheck(
          imported.document.children.filter(
            (child) => child instanceof CommonNode && child.type === "slide",
          ).length === 2,
          "ImportOptions must import both slides",
        );
        await assertRejects(
          "importPptx(signal: aborted)",
          () =>
            importPptx(new Uint8Array(baseEmitted.pptx), { signal: aborted }),
          isAbortReason,
        );
      },

      "root:FontOptions": async () => {
        const substituted = font("Option Probe", [], { substitute: true });
        const restricted = font("Option Probe", [], {
          substitute: false,
          embeddable: false,
        });
        assertCheck(
          substituted.substitute === true &&
            restricted.substitute === undefined &&
            restricted.embeddable === false,
          "FontOptions substitute and embeddable must be reflected on the sealed Font",
        );
        await assertRejects(
          "font(invalid substitute)",
          () => font("Option Probe", [], { substitute: "yes" as never }),
          (error) => error instanceof TypeError,
        );
      },

      "root:PathOptions": async () => {
        const nestedPath = "M0 0 L10 0 L10 10 L0 10 Z M2 2 L8 2 L8 8 L2 8 Z";
        const evenOdd = path(nestedPath, {
          viewBox: [10, 10],
          fillRule: "evenodd",
          fill: true,
          stroke: false,
        });
        const nonZero = path(nestedPath, {
          viewBox: [20, 10],
          fillRule: "nonzero",
          fill: false,
          stroke: true,
        });
        assertCheck(
          evenOdd.width === 10 &&
            nonZero.width === 20 &&
            JSON.stringify(evenOdd.paths[0]?.commands) !==
              JSON.stringify(nonZero.paths[0]?.commands) &&
            evenOdd.paths[0]?.fill === true &&
            nonZero.paths[0]?.fill === false &&
            evenOdd.paths[0]?.stroke === false &&
            nonZero.paths[0]?.stroke === true,
          "PathOptions viewBox/fillRule/fill/stroke must alter CustomGeometry",
        );
        const bytesA = await emitShapeEffectBytes({ geometry: evenOdd });
        const bytesB = await emitShapeEffectBytes({ geometry: nonZero });
        assertCheck(
          !sameBytes(bytesA, bytesB),
          "PathOptions perturbation must alter emitted PPTX bytes",
        );
        await assertRejects(
          "path(invalid viewBox)",
          () => path("M0 0 L10 10 Z", { viewBox: [0, 10] }),
          (error) => error instanceof CapabilityError,
        );
        await assertRejects(
          "path(invalid fillRule)",
          () =>
            path("M0 0 L10 10 Z", {
              viewBox: [10, 10],
              fillRule: "bad" as never,
            }),
          (error) => error instanceof CapabilityError,
        );
      },

      "root:EffectOptions": async () => {
        const fast = fade({
          duration: 200,
          delay: 0,
          easing: { accelerate: 0.2 },
        });
        const slow = fade({
          duration: 700,
          delay: 100,
          easing: { decelerate: 0.4 },
        });
        assertCheck(
          fast.duration === 200 && slow.duration === 700 && slow.delay === 100,
          "EffectOptions must set duration and delay on the effect declaration",
        );
        assertCheck(
          !sameBytes(
            await emitShapeEffectBytes({ enter: fast }),
            await emitShapeEffectBytes({ enter: slow }),
          ),
          "EffectOptions perturbation must alter emitted PPTX bytes",
        );
        await assertRejects(
          "fade(negative duration)",
          () =>
            resolve(buildShapeEffectDeck({ enter: fade({ duration: -10 }) })),
          (error) => error instanceof BuildError,
        );
      },

      "root:InstantEffectOptions": async () => {
        const immediate = appear({ delay: 0 });
        const delayed = appear({ delay: 150 });
        const delayedExit = disappear({ delay: 80 });
        assertCheck(
          immediate.preset === "appear" &&
            delayed.delay === 150 &&
            delayedExit.preset === "disappear" &&
            delayedExit.delay === 80,
          "InstantEffectOptions must construct appear/disappear with distinct delays",
        );
        assertCheck(
          !sameBytes(
            await emitShapeEffectBytes({ enter: immediate }),
            await emitShapeEffectBytes({ enter: delayed, exit: delayedExit }),
          ),
          "InstantEffectOptions perturbation must alter emitted PPTX bytes",
        );
        await assertRejects(
          "appear(negative delay)",
          () => resolve(buildShapeEffectDeck({ enter: appear({ delay: -5 }) })),
          (error) => error instanceof BuildError,
        );
      },

      "root:SpinOptions": async () => {
        const relative = spin({ by: 180, duration: 300 });
        const absolute = spin({ from: 0, to: 360, duration: 600 });
        assertCheck(
          relative.duration === 300 && absolute.duration === 600,
          "SpinOptions must construct distinct relative and endpoint spin effects",
        );
        assertCheck(
          !sameBytes(
            await emitShapeEffectBytes({ emphasis: relative }),
            await emitShapeEffectBytes({ emphasis: absolute }),
          ),
          "SpinOptions perturbation must alter emitted PPTX bytes",
        );
        await assertRejects(
          "spin(negative duration)",
          () =>
            resolve(buildShapeEffectDeck({ emphasis: spin({ duration: -1 }) })),
          (error) => error instanceof BuildError,
        );
      },

      "root:BreatheOptions": async () => {
        const slowBreathe = breathe({
          period: 1200,
          from: "#2563EB",
          to: "#059669",
        });
        const fastBreathe = breathe({
          period: 600,
          delay: 100,
          from: "#DC2626",
          to: "#F59E0B",
        });
        assertCheck(
          slowBreathe.duration === 1200 &&
            fastBreathe.duration === 600 &&
            fastBreathe.delay === 100,
          "BreatheOptions must set period, delay, and colors",
        );
        assertCheck(
          !sameBytes(
            await emitShapeEffectBytes({ emphasis: slowBreathe }),
            await emitShapeEffectBytes({ emphasis: fastBreathe }),
          ),
          "BreatheOptions perturbation must alter emitted PPTX bytes",
        );
        await assertRejects(
          "breathe(zero period)",
          () =>
            resolve(
              buildShapeEffectDeck({
                emphasis: breathe({
                  period: 0,
                  from: "#2563EB",
                  to: "#059669",
                }),
              }),
            ),
          (error) => error instanceof BuildError,
        );
      },

      "root:FillColorOptions": async () => {
        const firstFill = fillColor({
          from: "#2563EB",
          to: "#059669",
          duration: 300,
        });
        const secondFill = fillColor({
          from: "#0F172A",
          to: "#F59E0B",
          duration: 700,
          delay: 50,
        });
        assertCheck(
          firstFill.duration === 300 &&
            secondFill.duration === 700 &&
            secondFill.delay === 50,
          "FillColorOptions must set duration, delay, and colors",
        );
        assertCheck(
          !sameBytes(
            await emitShapeEffectBytes({ emphasis: firstFill }),
            await emitShapeEffectBytes({ emphasis: secondFill }),
          ),
          "FillColorOptions perturbation must alter emitted PPTX bytes",
        );
        await assertRejects(
          "fillColor(invalid color)",
          () =>
            resolve(
              buildShapeEffectDeck({
                emphasis: fillColor({
                  from: "not-a-color",
                  to: "#059669",
                }),
              }),
            ),
          (error) => error instanceof BuildError,
        );
      },

      "preview:PaintOptions": async () => {
        const onePage = await paint(baseResolution, { pages: [1] });
        const twoPages = await paint(baseResolution, { pages: [1, 2] });
        assertCheck(
          onePage.pages.length === 1 && twoPages.pages.length === 2,
          "PaintOptions.pages must select the requested page slice",
        );
        await assertRejects(
          "paint(out-of-range page)",
          () => paint(baseResolution, { pages: [99] }),
          (error) => error instanceof PreviewPageRangeError,
        );
        await assertRejects(
          "paint(signal: aborted)",
          () => paint(baseResolution, { signal: aborted }),
          isAbortReason,
        );
      },

      "preview:PreviewOptions": async () => {
        const selected = await previewEntry(buildTwoSlideOptionsDeck(), {
          pages: [2],
        });
        assertCheck(
          selected.pages.length === 1 &&
            selected.pages[0]?.id === "options-slide-2",
          "preview entry PreviewOptions.pages must render only slide 2",
        );
        await assertRejects(
          "preview entry(out-of-range page)",
          () => previewEntry(buildTwoSlideOptionsDeck(), { pages: [99] }),
          (error) => error instanceof PreviewPageRangeError,
        );
        await assertRejects(
          "preview entry(signal: aborted)",
          () => previewEntry(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "node:PngPaintOptions": async () => {
        const lowDpi = await paintPng(baseResolution, { pages: [1], dpi: 72 });
        const highDpi = await paintPng(baseResolution, {
          pages: [1],
          dpi: 144,
        });
        const lowBytes = lowDpi.pages[0]?.png;
        const highBytes = highDpi.pages[0]?.png;
        assertCheck(
          lowBytes !== undefined &&
            highBytes !== undefined &&
            lowBytes.byteLength > 0 &&
            highBytes.byteLength > 0 &&
            !sameBytes(lowBytes, highBytes),
          "PngPaintOptions.dpi perturbation must produce distinct PNG raster bytes",
        );
        await assertRejects(
          "paintPng(dpi: 0)",
          () => paintPng(baseResolution, { dpi: 0 }),
          (error) => error instanceof RangeError,
        );
        await assertRejects(
          "paintPng(out-of-range page)",
          () => paintPng(baseResolution, { pages: [99] }),
          (error) => error instanceof PreviewPageRangeError,
        );
        await assertRejects(
          "paintPng(signal: aborted)",
          () => paintPng(baseResolution, { signal: aborted }),
          isAbortReason,
        );
      },

      "node:NodeResolveOptions": async () => {
        const resolved = await nodeResolve(buildTwoSlideOptionsDeck(), {
          useSystemFonts: false,
        });
        assertCheck(
          resolved.slides.length === 2,
          "NodeResolveOptions must resolve both slides",
        );
        await assertRejects(
          "node resolve(capabilities: [])",
          () => nodeResolve(buildTwoSlideOptionsDeck(), { capabilities: [] }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "node resolve(invalid useSystemFonts)",
          () =>
            nodeResolve(buildTwoSlideOptionsDeck(), {
              useSystemFonts: "yes" as never,
            }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "node resolve(signal: aborted)",
          () => nodeResolve(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "node:NodeBuildOptions": async () => {
        const built = await nodeBuild(buildTwoSlideOptionsDeck(), {
          useSystemFonts: false,
          embedFonts: "subset",
          target: targets.transitional,
        });
        assertValidationClean(
          "NodeBuildOptions",
          await validatePptx(built.pptx),
        );
        assertCheck(
          built.report.slides.length === 2,
          "NodeBuildOptions must build both slides cleanly",
        );
        await assertRejects(
          "node build(capabilities: [])",
          () => nodeBuild(buildTwoSlideOptionsDeck(), { capabilities: [] }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "node build(signal: aborted)",
          () => nodeBuild(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "node:NodePreviewOptions": async () => {
        const rendered = await previewPng(buildTwoSlideOptionsDeck(), {
          pages: [1],
          dpi: 72,
          useSystemFonts: false,
        });
        assertCheck(
          rendered.pages.length === 1 &&
            rendered.pages[0]?.id === "options-slide-1" &&
            (rendered.pages[0]?.png?.byteLength ?? 0) > 0,
          "NodePreviewOptions must render page 1 to a non-empty PNG",
        );
        await assertRejects(
          "previewPng(dpi: -1)",
          () => previewPng(buildTwoSlideOptionsDeck(), { dpi: -1 }),
          (error) => error instanceof RangeError,
        );
        await assertRejects(
          "previewPng(signal: aborted)",
          () => previewPng(buildTwoSlideOptionsDeck(), { signal: aborted }),
          isAbortReason,
        );
      },

      "node:BuildFromSourceOptions": async () => {
        const defaultBuilt = await buildFromSource(sourceWorkspace.entryPath, {
          useSystemFonts: false,
          embedFonts: "subset",
        });
        const namedBuilt = await buildFromSource(sourceWorkspace.entryPath, {
          exportName: "NamedOptionsDeck",
          useSystemFonts: false,
          embedFonts: "full",
        });
        assertValidationClean(
          "BuildFromSourceOptions default",
          await validatePptx(defaultBuilt.pptx),
        );
        assertValidationClean(
          "BuildFromSourceOptions named",
          await validatePptx(namedBuilt.pptx),
        );
        assertCheck(
          defaultBuilt.report.slides.length === 2 &&
            namedBuilt.report.slides.length === 1 &&
            !sameBytes(defaultBuilt.pptx, namedBuilt.pptx),
          "BuildFromSourceOptions.exportName must select distinct deck exports",
        );
        await assertRejects(
          "buildFromSource(missing exportName)",
          () =>
            buildFromSource(sourceWorkspace.entryPath, {
              exportName: "MissingExport",
            }),
          (error) => error instanceof SourceLoadError,
        );
        await assertRejects(
          "buildFromSource(signal: aborted)",
          () => buildFromSource(sourceWorkspace.entryPath, { signal: aborted }),
          isAbortReason,
        );
      },

      "node:PreviewFromSourceOptions": async () => {
        const defaultPreview = await previewFromSource(
          sourceWorkspace.entryPath,
          {
            pages: [1],
            dpi: 72,
            useSystemFonts: false,
          },
        );
        const namedPreview = await previewFromSource(
          sourceWorkspace.entryPath,
          {
            exportName: "NamedOptionsDeck",
            dpi: 72,
            useSystemFonts: false,
          },
        );
        assertCheck(
          defaultPreview.pages.length === 1 &&
            defaultPreview.pages[0]?.id === "src-slide-1" &&
            namedPreview.pages.length === 1 &&
            namedPreview.pages[0]?.id === "named-slide" &&
            (namedPreview.pages[0]?.png?.byteLength ?? 0) > 0,
          "PreviewFromSourceOptions must honor exportName, pages, and dpi",
        );
        await assertRejects(
          "previewFromSource(pages: [0])",
          () => previewFromSource(sourceWorkspace.entryPath, { pages: [0] }),
          (error) => error instanceof RangeError,
        );
        await assertRejects(
          "previewFromSource(signal: aborted)",
          () =>
            previewFromSource(sourceWorkspace.entryPath, { signal: aborted }),
          isAbortReason,
        );
      },

      "node:ResolveFromSourceOptions": async () => {
        const defaultResolved = await resolveFromSource(
          sourceWorkspace.entryPath,
          { useSystemFonts: false },
        );
        const namedResolved = await resolveFromSource(
          sourceWorkspace.entryPath,
          { exportName: "NamedOptionsDeck", useSystemFonts: false },
        );
        assertCheck(
          defaultResolved.slides.length === 2 &&
            namedResolved.slides.length === 1 &&
            namedResolved.slides[0]?.id === "named-slide",
          "ResolveFromSourceOptions.exportName must resolve distinct source exports",
        );
        await assertRejects(
          "resolveFromSource(empty exportName)",
          () =>
            resolveFromSource(sourceWorkspace.entryPath, { exportName: "" }),
          (error) => error instanceof BuildError,
        );
        await assertRejects(
          "resolveFromSource(missing exportName)",
          () =>
            resolveFromSource(sourceWorkspace.entryPath, {
              exportName: "MissingExport",
            }),
          (error) => error instanceof SourceLoadError,
        );
        await assertRejects(
          "resolveFromSource(signal: aborted)",
          () =>
            resolveFromSource(sourceWorkspace.entryPath, { signal: aborted }),
          isAbortReason,
        );
      },

      "react:ExpandDocumentOptions": async () => {
        const expanded = await expandDocument(
          React.createElement(
            Deck,
            { width: 1280, height: 720 },
            React.createElement(Slide, { id: "react-doc-slide" }),
          ),
          {},
        );
        assertCheck(
          expanded.type === "deck" && expanded.children.length === 1,
          "ExpandDocumentOptions must expand a JSX Deck into a CommonNode document",
        );
        await assertRejects(
          "expandDocument(signal: aborted)",
          () =>
            expandDocument(
              React.createElement(
                Deck,
                { width: 1280, height: 720 },
                React.createElement(Slide, { id: "react-doc-aborted" }),
              ),
              { signal: aborted },
            ),
          isAbortReason,
        );
      },

      "react:ExpandFragmentOptions": async () => {
        const nodes = await expandFragment(
          React.createElement(Shape, {
            id: "react-frag-shape",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 100,
              height: 50,
            },
          }),
          {},
        );
        assertCheck(
          nodes.length === 1 && nodes[0]?.type === "shape",
          "ExpandFragmentOptions must expand a JSX fragment into editable nodes",
        );
        await assertRejects(
          "expandFragment(signal: aborted)",
          () =>
            expandFragment(
              React.createElement(Shape, { id: "react-frag-aborted" }),
              { signal: aborted },
            ),
          isAbortReason,
        );
      },

      "react:AppendJSXOptions": async () => {
        const targetSlide = slide({ id: "react-append-host" });
        const appended = await appendJSX(
          targetSlide,
          React.createElement(Shape, {
            id: "react-append-shape",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 100,
              height: 50,
            },
          }),
          {},
        );
        assertCheck(
          appended.length === 1 && targetSlide.children.length === 1,
          "AppendJSXOptions must commit expanded JSX nodes onto the target container",
        );
        await assertRejects(
          "appendJSX(signal: aborted)",
          () =>
            appendJSX(
              targetSlide,
              React.createElement(Shape, { id: "react-append-aborted" }),
              { signal: aborted },
            ),
          isAbortReason,
        );
        assertCheck(
          targetSlide.children.length === 1,
          "Aborted appendJSX must leave the target container unchanged",
        );
      },
    };

    const extractedKeys = new Set(
      surface.options.map((option) => `${option.module}:${option.typeName}`),
    );
    const handlerKeys = new Set(Object.keys(handlers));
    const missingHandlers = [...extractedKeys].filter(
      (key) => !handlerKeys.has(key),
    );
    const staleHandlers = [...handlerKeys].filter(
      (key) => !extractedKeys.has(key),
    );
    assertCheck(
      missingHandlers.length === 0 && staleHandlers.length === 0,
      `Public option handlers drifted from extracted surface: missing=[${missingHandlers.join(", ")}] stale=[${staleHandlers.join(", ")}]`,
    );

    for (const option of surface.options) {
      const key = `${option.module}:${option.typeName}`;
      await handlers[key]!();
    }

    // Exercise the full `t`-way covering array for every public `*Options` bag with discrete slots
    // against its real public entry point and record observations/rejections for certification.
    const emptyResolution = await resolve(buildEmptyOptionsDeck());
    const chartByValues = new Set([
      "category",
      "categoryElements",
      "series",
      "seriesElements",
    ]);
    const buildEffectTargetDeck = (
      field: "enter" | "emphasis",
      effectValue: unknown,
      byValue: unknown,
    ): CommonNode => {
      const isChart = typeof byValue === "string" && chartByValues.has(byValue);
      const targetNode = isChart
        ? chart({
            id: "opt-effect-chart",
            [field]: effectValue,
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 300,
              height: 200,
            },
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "S", values: [1, 2] }],
              },
            ],
          } as never)
        : text(undefined, {
            id: "opt-effect-text",
            [field]: effectValue,
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 300,
              height: 80,
            },
          }).append(
            paragraph(undefined, { id: "opt-effect-p" }).append(
              span("Option effect probe", { id: "opt-effect-span" }),
            ),
          );
      return deck({ width: 1280, height: 720 }).append(
        slide({ id: "opt-effect-slide" }).append(targetNode),
      );
    };

    const optionInvocations: Readonly<Record<string, OptionBagInvocation>> = {
      "root:ResolveOptions": async (bag) => {
        await resolve(buildEmptyOptionsDeck(), bag);
      },
      "root:EmitOptions": async (bag) => {
        const emitted = await emit(emptyResolution, bag);
        if (emitted.pptx.byteLength === 0) {
          throw new Error("EmitOptions t-way case produced empty PPTX");
        }
      },
      "root:BuildOptions": async (bag) => {
        const built = await build(buildEmptyOptionsDeck(), bag);
        if (built.pptx.byteLength === 0) {
          throw new Error("BuildOptions t-way case produced empty PPTX");
        }
      },
      "root:PreviewOptions": async (bag) => {
        await preview(buildEmptyOptionsDeck(), bag);
      },
      "root:CodegenOptions": async (bag) => {
        codegen(buildEmptyOptionsDeck(), bag as never);
      },
      "root:ImportOptions": async (bag) => {
        await importPptx(new Uint8Array(baseEmitted.pptx), bag);
      },
      "root:FontOptions": async (bag) => {
        font("Option Matrix Probe", [], bag);
      },
      "root:PathOptions": async (bag) => {
        path("M0 0 L10 0 L10 10 Z", {
          viewBox: [10, 10],
          ...bag,
        } as never);
      },
      "root:EffectOptions": async (bag) => {
        await resolve(buildEffectTargetDeck("enter", fade(bag), bag["by"]));
      },
      "root:InstantEffectOptions": async (bag) => {
        await resolve(buildEffectTargetDeck("enter", appear(bag), bag["by"]));
      },
      "root:SpinOptions": async (bag) => {
        await resolve(buildEffectTargetDeck("emphasis", spin(bag), bag["by"]));
      },
      "root:BreatheOptions": async (bag) => {
        await resolve(
          buildShapeEffectDeck({
            emphasis: breathe({
              from: "#2563EB",
              to: "#059669",
              ...bag,
            } as never),
          }),
        );
      },
      "root:FillColorOptions": async (bag) => {
        await resolve(
          buildShapeEffectDeck({
            emphasis: fillColor({
              from: "#2563EB",
              to: "#059669",
              duration: 300,
              ...bag,
            }),
          }),
        );
      },
      "preview:PaintOptions": async (bag) => {
        await paint(baseResolution, bag);
      },
      "preview:PreviewOptions": async (bag) => {
        await previewEntry(buildEmptyOptionsDeck(), bag);
      },
      "node:PngPaintOptions": async (bag) => {
        await paintPng(baseResolution, {
          pages: [1],
          dpi: 72,
          ...bag,
        });
      },
      "node:NodeResolveOptions": async (bag) => {
        await nodeResolve(buildEmptyOptionsDeck(), {
          useSystemFonts: false,
          ...bag,
        });
      },
      "node:NodeBuildOptions": async (bag) => {
        const built = await nodeBuild(buildEmptyOptionsDeck(), {
          useSystemFonts: false,
          ...bag,
        });
        if (built.pptx.byteLength === 0) {
          throw new Error("NodeBuildOptions t-way case produced empty PPTX");
        }
      },
      "node:NodePreviewOptions": async (bag) => {
        await previewPng(buildEmptyOptionsDeck(), {
          pages: [1],
          dpi: 72,
          useSystemFonts: false,
          ...bag,
        });
      },
      "node:ResolveFromSourceOptions": async (bag) => {
        await resolveFromSource(sourceWorkspace.entryPath, {
          exportName: "EmptyOptionsDeck",
          useSystemFonts: false,
          ...bag,
        });
      },
      "node:BuildFromSourceOptions": async (bag) => {
        const built = await buildFromSource(sourceWorkspace.entryPath, {
          exportName: "EmptyOptionsDeck",
          useSystemFonts: false,
          ...bag,
        });
        if (built.pptx.byteLength === 0) {
          throw new Error(
            "BuildFromSourceOptions t-way case produced empty PPTX",
          );
        }
      },
      "node:PreviewFromSourceOptions": async (bag) => {
        await previewFromSource(sourceWorkspace.entryPath, {
          exportName: "EmptyOptionsDeck",
          pages: [1],
          dpi: 72,
          useSystemFonts: false,
          ...bag,
        });
      },
      "react:ExpandDocumentOptions": async (bag) => {
        await expandDocument(
          React.createElement(
            Deck,
            { width: 1280, height: 720 },
            React.createElement(Slide, { id: "options-react-doc-slide" }),
          ),
          bag,
        );
      },
      "react:ExpandFragmentOptions": async (bag) => {
        await expandFragment(
          React.createElement(Shape, {
            id: "options-react-fragment",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 100,
              height: 50,
            },
          }),
          bag,
        );
      },
      "react:AppendJSXOptions": async (bag) => {
        await appendJSX(
          slide({ id: "options-react-append-host" }),
          React.createElement(Shape, {
            id: "options-react-append",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 100,
              height: 50,
            },
          }),
          bag,
        );
      },
    };

    const invocationKeys = new Set(Object.keys(optionInvocations));
    const missingInvocations = [...extractedKeys].filter(
      (key) => !invocationKeys.has(key),
    );
    const staleInvocations = [...invocationKeys].filter(
      (key) => !extractedKeys.has(key),
    );
    assertCheck(
      missingInvocations.length === 0 && staleInvocations.length === 0,
      `Public option invocations drifted from extracted surface: missing=[${missingInvocations.join(", ")}] stale=[${staleInvocations.join(", ")}]`,
    );

    const invokeOptionBag = async (
      optionKey: string,
      bag: Readonly<Record<string, unknown>>,
    ): Promise<void> => {
      checkedAssertions += 1;
      await invokeRegisteredOptionBag(optionInvocations, optionKey, bag);
    };

    const dualStyleOptionFont = font("Option Dual Style", [
      {
        weight: 400,
        style: "normal",
        data: readFileSync(
          new URL("../assets/fonts/Jost-400-Book.ttf", import.meta.url),
        ),
      },
      {
        weight: 400,
        style: "italic",
        data: readFileSync(
          new URL("../assets/fonts/Jost-400-Italic.ttf", import.meta.url),
        ),
      },
    ]);

    const buildOptionBag = (
      slots: readonly VariedSlot[],
    ): Record<string, unknown> => {
      const bag: Record<string, unknown> = {};
      for (const slot of slots) setOptionPath(bag, slot.path, slot.value);
      if (
        typeof bag["target"] === "object" &&
        bag["target"] !== null &&
        !Array.isArray(bag["target"]) &&
        (bag["target"] as Record<string, unknown>)["name"] === undefined
      ) {
        (bag["target"] as Record<string, unknown>)["name"] = "generated-target";
      }
      return bag;
    };

    for (const target of optionTargets) {
      const optionSpec = surface.options.find(
        (option) =>
          option.module === target.module &&
          option.typeName === target.typeName,
      );
      const optionKey = `${target.module}:${target.typeName}`;
      if (
        optionSpec?.type.kind === "object" &&
        optionSpec.type.properties.some((property) => property.name === "fonts")
      ) {
        const fontBag = { fonts: [dualStyleOptionFont] };
        await invokeOptionBag(optionKey, fontBag);
        optionObservations.push({ specId: target.specId, values: fontBag });
      }
      const slots = deriveOptionSlots(surface, target);
      if (slots.length === 0) continue;
      const plan = generateCoveringArrayPlan(slots, strength);
      for (const row of plan.rows) {
        const variedSlots: VariedSlot[] = [];
        for (let column = 0; column < plan.parameters.length; column += 1) {
          const parameter = plan.parameters[column]!;
          const value = parameter.values[row[column]!];
          variedSlots.push({ path: parameter.path, value });
        }
        const bag = buildOptionBag(variedSlots);
        try {
          await invokeOptionBag(optionKey, bag);
          optionObservations.push({ specId: target.specId, values: bag });
        } catch (error) {
          if (error instanceof BuildError) {
            const isolatedSlots = await isolateMinimalRejection(
              variedSlots,
              strength,
              async (subset) =>
                invokeOptionBag(optionKey, buildOptionBag(subset)),
            );
            confirmedOptionRejections.push({
              specId: target.specId,
              module: target.module,
              typeName: target.typeName,
              isolatedCaseCount: 1,
              diagnostics: error.diagnostics,
              variedSlots: isolatedSlots,
            });
            continue;
          }
          throw new Error(
            `Public option t-way case failed for ${optionKey} ${JSON.stringify(bag)}: ${describeError(error)}`,
            { cause: error },
          );
        }
      }
    }

    return {
      checkedOptionTypes: surface.options.length,
      checkedAssertions,
      optionObservations,
      confirmedOptionRejections,
    };
  } finally {
    await rm(sourceWorkspace.root, { recursive: true, force: true });
  }
}
