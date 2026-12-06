/**
 * Independent post-run coverage certifier.
 *
 * This module deliberately does not import `ipog.ts`, `base-templates.ts`, `boundary-values.ts` or
 * any generator state. It receives the pruned public coverage model, enumerates every theoretical
 * `t`-way tuple itself, reads actual authored nodes from verified decks, and audits single-case
 * rejection certificates. The equation it enforces is `U \ (O ∪ R) = ∅`.
 */
import type { BuildDiagnostic, CommonNode } from "@officedk/pptxdk";

import type { PublicTypeNode } from "../public-type-extractor/extract-public-types.ts";
import { walkDocumentNodes } from "../public-type-extractor/walk-document-nodes.ts";

export type CoverageSpec = {
  readonly id: string;
  readonly declaration: string;
  /** Pruned public type model; literal leaves are the independently varied slots. */
  readonly model: PublicTypeNode;
};

export type CertifierVerifiedDeck = {
  readonly specId: string;
  readonly document: CommonNode;
};

export type CertifierRejection = {
  readonly specId: string;
  readonly declaration: string;
  readonly isolatedCaseCount: number;
  readonly diagnostics: readonly BuildDiagnostic[];
  readonly props: Readonly<Record<string, unknown>>;
};

export type CertifierInput = {
  readonly specs: readonly CoverageSpec[];
  readonly verifiedDecks: readonly CertifierVerifiedDeck[];
  readonly confirmedRejections: readonly CertifierRejection[];
  readonly strength: number;
};

export type SpecCoverage = {
  readonly specId: string;
  readonly theoretical: number;
  readonly observed: number;
  readonly rejected: number;
  readonly missing: number;
};

export type CoverageCertificate = {
  readonly specs: readonly SpecCoverage[];
  readonly theoretical: number;
  readonly observed: number;
  readonly rejected: number;
};

export class CoverageCertificationError extends Error {
  readonly missing: readonly string[];
  readonly coverage: CoverageCertificate;

  constructor(coverage: CoverageCertificate, missing: readonly string[]) {
    super(
      `Coverage certification failed: ${missing.length} of ${coverage.theoretical} theoretical tuples are absent from observed and confirmed-rejected sets. Missing examples:\n${missing
        .slice(0, 20)
        .join("\n")}`,
    );
    this.name = "CoverageCertificationError";
    this.missing = missing;
    this.coverage = coverage;
  }
}

export class InvalidRejectionCertificateError extends Error {
  readonly rejection: CertifierRejection;

  constructor(rejection: CertifierRejection, reason: string) {
    super(
      `Invalid rejection certificate for ${rejection.specId}: ${reason} (isolatedCaseCount=${rejection.isolatedCaseCount}, diagnostics=${rejection.diagnostics.length})`,
    );
    this.name = "InvalidRejectionCertificateError";
    this.rejection = rejection;
  }
}

type SlotDomain = {
  readonly path: string;
  readonly values: readonly unknown[];
};

function canonical(value: unknown): string {
  return `${typeof value}:${JSON.stringify(value)}`;
}

function collectSlots(model: PublicTypeNode): readonly SlotDomain[] {
  const slots: SlotDomain[] = [];
  const visit = (node: PublicTypeNode, path: string): void => {
    switch (node.kind) {
      case "literal":
        slots.push({ path, values: [node.value] });
        return;
      case "union": {
        const literals = node.members.filter(
          (member): member is Extract<PublicTypeNode, { kind: "literal" }> =>
            member.kind === "literal",
        );
        if (literals.length === node.members.length && literals.length > 0) {
          slots.push({
            path,
            values: literals.map((literal) => literal.value),
          });
          return;
        }
        for (const member of node.members) visit(member, path);
        return;
      }
      case "array":
        visit(node.element, `${path}[0]`);
        return;
      case "object":
        for (const field of node.properties) {
          visit(field.type, path === "" ? field.name : `${path}.${field.name}`);
        }
        return;
      case "scalar":
      case "null":
      case "never":
      case "opaque":
      case "tuple":
      case "cycle":
        return;
    }
  };
  visit(model, "");
  return slots;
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

function valueProducts(
  slots: readonly SlotDomain[],
): readonly (readonly (readonly [string, unknown])[])[] {
  const result: (readonly [string, unknown])[][] = [];
  const current: [string, unknown][] = [];
  const visit = (index: number): void => {
    if (index === slots.length) {
      result.push([...current]);
      return;
    }
    const slot = slots[index]!;
    for (const value of slot.values) {
      current.push([slot.path, value]);
      visit(index + 1);
      current.pop();
    }
  };
  visit(0);
  return result;
}

function tupleKey(
  specId: string,
  entries: readonly (readonly [string, unknown])[],
): string {
  const sorted = [...entries].sort((left, right) =>
    left[0].localeCompare(right[0]),
  );
  return [
    specId,
    ...sorted.map(([path, value]) => `${path}=${canonical(value)}`),
  ].join("\u0000");
}

function enumerateTheoreticalTuples(
  spec: CoverageSpec,
  strength: number,
): Set<string> {
  const slots = collectSlots(spec.model);
  if (slots.length === 0) return new Set();
  const width = Math.min(strength, slots.length);
  const tuples = new Set<string>();
  for (const combination of chooseCombinations(slots, width)) {
    for (const values of valueProducts(combination)) {
      tuples.add(tupleKey(spec.id, values));
    }
  }
  return tuples;
}

type FlatProps = ReadonlyMap<string, unknown>;

function flattenProps(
  value: unknown,
  path: string,
  out: Map<string, unknown>,
): void {
  if (typeof value !== "object" || value === null) {
    if (path !== "") out.set(path, value);
    return;
  }
  if (value instanceof Uint8Array || value instanceof Date) return;
  if (Array.isArray(value)) {
    for (let index = 0; index < value.length; index += 1) {
      flattenProps(value[index], `${path}[${index}]`, out);
    }
    return;
  }
  for (const [key, child] of Object.entries(value)) {
    flattenProps(child, path === "" ? key : `${path}.${key}`, out);
  }
}

function flattenDocumentNode(node: CommonNode): FlatProps {
  const out = new Map<string, unknown>();
  flattenProps(node.props, "", out);
  return out;
}

function observedTuplesForNode(
  spec: CoverageSpec,
  domainByPath: ReadonlyMap<string, ReadonlySet<string>>,
  flat: FlatProps,
  strength: number,
): readonly string[] {
  const assigned: (readonly [string, unknown])[] = [];
  for (const [path, value] of flat) {
    const domain = domainByPath.get(path);
    if (domain !== undefined && domain.has(canonical(value))) {
      assigned.push([path, value]);
    }
  }
  const width = Math.min(strength, assigned.length);
  if (width === 0) return [];
  const keys: string[] = [];
  for (const combination of chooseCombinations(assigned, width)) {
    keys.push(tupleKey(spec.id, combination));
  }
  return keys;
}

function domainMap(
  slots: readonly SlotDomain[],
): ReadonlyMap<string, ReadonlySet<string>> {
  return new Map(
    slots.map((slot) => [
      slot.path,
      new Set(slot.values.map((value) => canonical(value))),
    ]),
  );
}

function assertRejectionCertificate(rejection: CertifierRejection): void {
  if (rejection.isolatedCaseCount !== 1) {
    throw new InvalidRejectionCertificateError(
      rejection,
      "rejection must be confirmed by exactly one isolated case",
    );
  }
  if (rejection.diagnostics.length === 0) {
    throw new InvalidRejectionCertificateError(
      rejection,
      "rejection must carry at least one BuildDiagnostic",
    );
  }
  for (const diagnostic of rejection.diagnostics) {
    if (diagnostic.code.trim() === "" || diagnostic.path.trim() === "") {
      throw new InvalidRejectionCertificateError(
        rejection,
        "every BuildDiagnostic must have a non-empty code and path",
      );
    }
  }
}

/**
 * Independently recomputes `U`, observes `O` from verified authored decks, audits `R`, and asserts
 * that the only uncovered tuples are absent from the theoretical set itself.
 */
export function certifyCoverage(input: CertifierInput): CoverageCertificate {
  if (!Number.isInteger(input.strength) || input.strength < 1) {
    throw new RangeError(`Coverage strength must be a positive integer.`);
  }
  const specById = new Map(input.specs.map((spec) => [spec.id, spec]));
  if (specById.size !== input.specs.length) {
    throw new Error("Coverage specs contain duplicate ids.");
  }

  const verifiedBySpec = new Map<string, CertifierVerifiedDeck[]>();
  for (const deck of input.verifiedDecks) {
    if (!specById.has(deck.specId)) {
      throw new Error(
        `Verified deck references unknown coverage spec ${deck.specId}.`,
      );
    }
    const bucket = verifiedBySpec.get(deck.specId) ?? [];
    bucket.push(deck);
    verifiedBySpec.set(deck.specId, bucket);
  }

  const rejectionsBySpec = new Map<string, CertifierRejection[]>();
  for (const rejection of input.confirmedRejections) {
    if (!specById.has(rejection.specId)) {
      throw new Error(
        `Rejection certificate references unknown coverage spec ${rejection.specId}.`,
      );
    }
    const spec = specById.get(rejection.specId)!;
    if (rejection.declaration !== spec.declaration) {
      throw new InvalidRejectionCertificateError(
        rejection,
        `declaration ${JSON.stringify(rejection.declaration)} does not match spec declaration ${JSON.stringify(spec.declaration)}`,
      );
    }
    assertRejectionCertificate(rejection);
    const bucket = rejectionsBySpec.get(rejection.specId) ?? [];
    bucket.push(rejection);
    rejectionsBySpec.set(rejection.specId, bucket);
  }

  const coverage: SpecCoverage[] = [];
  const missing: string[] = [];
  for (const spec of input.specs) {
    const slots = collectSlots(spec.model);
    if (slots.length === 0) {
      throw new CoverageCertificationError(
        {
          specs: coverage,
          theoretical: 0,
          observed: 0,
          rejected: 0,
        },
        [`${spec.id} has no coverable slots`],
      );
    }
    const domains = domainMap(slots);
    const theoretical = enumerateTheoreticalTuples(spec, input.strength);
    const observed = new Set<string>();
    for (const deck of verifiedBySpec.get(spec.id) ?? []) {
      if (spec.declaration === "deck") {
        for (const key of observedTuplesForNode(
          spec,
          domains,
          flattenDocumentNode(deck.document),
          input.strength,
        )) {
          observed.add(key);
        }
        continue;
      }
      walkDocumentNodes(deck.document, (node) => {
        if (node.type !== spec.declaration) return;
        for (const key of observedTuplesForNode(
          spec,
          domains,
          flattenDocumentNode(node),
          input.strength,
        )) {
          observed.add(key);
        }
      });
    }
    if (observed.size === 0) {
      throw new CoverageCertificationError(
        {
          specs: coverage,
          theoretical: theoretical.size,
          observed: 0,
          rejected: 0,
        },
        [`${spec.id} has no observed positive tuples`],
      );
    }

    const rejected = new Set<string>();
    for (const rejection of rejectionsBySpec.get(spec.id) ?? []) {
      const flat = new Map<string, unknown>();
      flattenProps(rejection.props, "", flat);
      for (const key of observedTuplesForNode(
        spec,
        domains,
        flat,
        input.strength,
      )) {
        rejected.add(key);
      }
    }

    let missingForSpec = 0;
    for (const key of theoretical) {
      if (observed.has(key) || rejected.has(key)) continue;
      missingForSpec += 1;
      if (missing.length < 200) {
        missing.push(key.replaceAll("\u0000", " | "));
      }
    }
    coverage.push({
      specId: spec.id,
      theoretical: theoretical.size,
      observed: observed.size,
      rejected: rejected.size,
      missing: missingForSpec,
    });
  }

  const certificate: CoverageCertificate = {
    specs: coverage,
    theoretical: coverage.reduce((sum, item) => sum + item.theoretical, 0),
    observed: coverage.reduce((sum, item) => sum + item.observed, 0),
    rejected: coverage.reduce((sum, item) => sum + item.rejected, 0),
  };
  if (missing.length > 0) {
    throw new CoverageCertificationError(certificate, missing);
  }
  return certificate;
}
