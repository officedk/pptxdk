/**
 * The single generation-layer exit that produces PPTX bytes.
 *
 * Every positive case goes through the total-function binary contract exactly once here:
 * `resolve -> emit -> validatePptx -> paint -> importPptx -> resolve -> emit -> validatePptx`.
 * Failures are bisected down to one case before they may enter the confirmed-rejection ledger, so
 * a single illegal declaration can never mask its valid neighbours.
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

type PreparedCase = {
  readonly index: number;
  readonly props: Readonly<Record<string, unknown>>;
  readonly summary: string;
  /** Rebuilds the declaration nodes for every composition attempt; nodes cannot be reattached. */
  buildFragment(): CaseFragment;
};

type RunContext = {
  readonly spec: GenerationSpec;
  readonly ledger: Ledger;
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

function describeError(error: unknown): string {
  if (error instanceof Error) return `${error.name}: ${error.message}`;
  return String(error);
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

async function paintProjection(
  resolution: Resolution,
): Promise<{ readonly text: string; readonly errors: number }> {
  const { pages } = await paint(resolution);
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

async function verifyPositiveArtifact(
  document: CommonNode,
): Promise<Uint8Array> {
  const resolution = await resolve(document);
  const { pptx } = await emit(resolution);
  const validation = await validatePptx(pptx);
  assertValidationClean("Initial artifact", validation);
  // `paint` must not throw. Missing-font preview diagnostics are allowed because the generated
  // cases deliberately use theme defaults instead of embedding a test font on every node. The
  // projection is only materialized for perturbation comparisons, not for every batch.
  await paint(resolution);

  const imported = await importPptx(new Uint8Array(pptx));
  const roundtripResolution = await resolve(imported.document);
  const roundtrip = await emit(roundtripResolution);
  const roundtripValidation = await validatePptx(roundtrip.pptx);
  assertValidationClean("Roundtrip artifact", roundtripValidation);
  return pptx;
}

function formatCaseFailure(item: PreparedCase, error: unknown): Error {
  return new Error(
    `Generative case failed: ${item.summary}\n${describeError(error)}`,
  );
}

async function executeBatchWithBisect(
  context: RunContext,
  cases: readonly PreparedCase[],
): Promise<void> {
  if (cases.length === 0) return;

  let document: CommonNode;
  try {
    document = composeBatchDeck(context.spec, cases);
  } catch (error) {
    if (!(error instanceof BuildError)) {
      if (cases.length > 1) {
        const mid = Math.floor(cases.length / 2);
        await executeBatchWithBisect(context, cases.slice(0, mid));
        await executeBatchWithBisect(context, cases.slice(mid));
        return;
      }
      throw formatCaseFailure(cases[0]!, error);
    }
    if (cases.length === 1) {
      context.ledger.recordConfirmedRejection({
        specId: context.spec.id,
        declaration: context.spec.declaration,
        isolatedCaseCount: 1,
        diagnostics: error.diagnostics,
        props: cases[0]!.props,
        summary: cases[0]!.summary,
      });
      return;
    }
    const mid = Math.floor(cases.length / 2);
    await executeBatchWithBisect(context, cases.slice(0, mid));
    await executeBatchWithBisect(context, cases.slice(mid));
    return;
  }

  try {
    await verifyPositiveArtifact(document);
  } catch (error) {
    if (error instanceof BuildError) {
      if (cases.length === 1) {
        context.ledger.recordConfirmedRejection({
          specId: context.spec.id,
          declaration: context.spec.declaration,
          isolatedCaseCount: 1,
          diagnostics: error.diagnostics,
          props: cases[0]!.props,
          summary: cases[0]!.summary,
        });
        return;
      }
      const mid = Math.floor(cases.length / 2);
      await executeBatchWithBisect(context, cases.slice(0, mid));
      await executeBatchWithBisect(context, cases.slice(mid));
      return;
    }
    if (cases.length > 1) {
      const mid = Math.floor(cases.length / 2);
      await executeBatchWithBisect(context, cases.slice(0, mid));
      await executeBatchWithBisect(context, cases.slice(mid));
      return;
    }
    throw formatCaseFailure(cases[0]!, error);
  }

  context.ledger.recordVerifiedDeck(context.spec.id, document);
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

/**
 * Runs every generated case for the given specs and strength through the binary contract.
 * Cases that fail with a typed `BuildError` are recorded only after a single-case retry.
 */
export async function runGenerativeOracle(
  specs: readonly GenerationSpec[],
  strength: number,
): Promise<GenerativeOracleResult> {
  const ledger = new Ledger();
  const stats: SpecRunStats[] = [];

  for (const spec of specs) {
    const startedAt = performance.now();
    const plan = generateCoveringArrayPlan(spec.slots, strength);
    const prepared: PreparedCase[] = [];
    for (let rowIndex = 0; rowIndex < plan.rows.length; rowIndex += 1) {
      const row = plan.rows[rowIndex]!;
      const assignments = new Map<string, unknown>();
      for (let column = 0; column < plan.parameters.length; column += 1) {
        const parameter = plan.parameters[column]!;
        assignments.set(parameter.path, parameter.values[row[column]!]);
      }
      let fragment: CaseFragment;
      try {
        fragment = spec.build(assignments, rowIndex);
      } catch (error) {
        if (error instanceof BuildError) {
          ledger.recordConfirmedRejection({
            specId: spec.id,
            declaration: spec.declaration,
            isolatedCaseCount: 1,
            diagnostics: error.diagnostics,
            props: spec.propsFor(assignments, rowIndex),
            summary: `${spec.id} constructor case ${rowIndex}`,
          });
          continue;
        }
        throw new Error(
          `Generative case constructor crashed: ${spec.id} case ${rowIndex}: ${describeError(error)}`,
          { cause: error },
        );
      }
      prepared.push({
        index: rowIndex,
        props: fragment.props,
        summary: fragment.summary,
        buildFragment: () => spec.build(assignments, rowIndex),
      });
    }

    const size = batchSize(spec);
    for (let offset = 0; offset < prepared.length; offset += size) {
      await executeBatchWithBisect(
        { spec, ledger },
        prepared.slice(offset, offset + size),
      );
    }
    const rejected = ledger.confirmedRejections.filter(
      (rejection) => rejection.specId === spec.id,
    ).length;
    stats.push({
      specId: spec.id,
      generated: plan.rows.length,
      rejected,
      verified: plan.rows.length - rejected,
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

/** Runs every boundary candidate; a typed BuildError is an acceptable rejection. */
export async function runBoundaryOracle(
  probes: readonly BoundaryProbe[],
): Promise<BoundaryOracleResult> {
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
      try {
        await verifyPositiveArtifact(document);
        verified += 1;
      } catch (error) {
        if (error instanceof BuildError) {
          rejected += 1;
          continue;
        }
        throw new Error(
          `Boundary probe ${probe.id} candidate ${JSON.stringify(candidate)} produced an invalid positive artifact: ${describeError(error)}`,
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
): Promise<void> {
  try {
    await verifyPositiveArtifact(document);
  } catch (error) {
    throw new Error(`Positive deck ${label} failed: ${describeError(error)}`, {
      cause: error,
    });
  }
}

/** Builds the production stage bindings for the perturbation oracle. */
export function createOracleStageBindings(): OracleStageBindings {
  return {
    resolveStage: (document) => resolve(document),
    emitStage: async (resolution, options) =>
      (await emit(resolution, options)).pptx,
    observeStage: async (resolution) =>
      (await paintProjection(resolution)).text,
  };
}

/** Compares emitted packages without inspecting their business XML. */
export function samePackage(left: Uint8Array, right: Uint8Array): boolean {
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }
  return true;
}

/** Summary string for a confirmed rejection, used by diagnostics and the deep-sweep CLI. */
export function rejectionSummary(rejection: ConfirmedRejection): string {
  return `${rejection.summary} -> ${diagnosticsText(rejection.diagnostics)}`;
}
