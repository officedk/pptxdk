import { CommonNode, type BuildDiagnostic } from "@officedk/pptxdk";
import { deck } from "@officedk/pptxdk/vanilla";
import { describe, expect, it } from "vitest";

import {
  buildLinePortCounterexampleSpec,
  buildPerturbationProbes,
} from "./base-templates.ts";
import {
  CoverageCertificationError,
  InvalidRejectionCertificateError,
  certifyCoverage,
} from "./coverage-certifier.ts";
import { generateCoveringArrayPlan } from "./ipog.ts";
import {
  createOracleStageBindings,
  runGenerativeOracle,
} from "./oracle-runner.ts";
import {
  SilentParameterSwallowingError,
  runPerturbationOracle,
} from "./perturbation-oracle.ts";

function composeSingle(fragment: {
  readonly deckProps: Parameters<typeof deck>[0];
  readonly masters: readonly CommonNode[];
  readonly slides: readonly CommonNode[];
  readonly sections: readonly CommonNode[];
}): CommonNode {
  const document = deck(fragment.deckProps);
  if (fragment.sections.length > 0) document.append(...fragment.sections);
  if (fragment.masters.length > 0) document.append(...fragment.masters);
  if (fragment.slides.length > 0) document.append(...fragment.slides);
  return document;
}

function syntheticDiagnostic(): BuildDiagnostic {
  return {
    code: "invalid-prop",
    path: "line",
    message: "synthetic rejection for certificate validation",
  } as unknown as BuildDiagnostic;
}

describe("coverage certifier", () => {
  it("reports the exact missing pair after one carrier is removed", async () => {
    const spec = buildLinePortCounterexampleSpec();
    const result = await runGenerativeOracle([spec], 2);
    expect(result.verifiedDecks).toHaveLength(1);
    const document = result.verifiedDecks[0]!.document;

    let removed = false;
    for (const child of document.children) {
      if (!(child instanceof CommonNode)) continue;
      const lineNode = child.children.find(
        (node): node is CommonNode =>
          node instanceof CommonNode && node.type === "line",
      );
      if (lineNode === undefined) continue;
      const from = lineNode.props["from"] as
        | { readonly port?: unknown }
        | undefined;
      const to = lineNode.props["to"] as
        | { readonly port?: unknown }
        | undefined;
      if (from?.port === "left" && to?.port === "bottom") {
        child.remove();
        removed = true;
        break;
      }
    }
    expect(removed).toBe(true);

    let error: unknown;
    try {
      certifyCoverage({
        specs: [
          { id: spec.id, declaration: spec.declaration, model: spec.model },
        ],
        verifiedDecks: result.verifiedDecks,
        confirmedRejections: result.confirmedRejections,
        strength: 2,
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(CoverageCertificationError);
    const certification = error as CoverageCertificationError;
    expect(certification.missing).toHaveLength(1);
    expect(certification.missing[0]).toContain('from.port=string:"left"');
    expect(certification.missing[0]).toContain('to.port=string:"bottom"');
  });

  it("rejects a rejection certificate that claims more than one isolated case", () => {
    const spec = buildLinePortCounterexampleSpec();
    expect(() =>
      certifyCoverage({
        specs: [
          { id: spec.id, declaration: spec.declaration, model: spec.model },
        ],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: spec.id,
            declaration: spec.declaration,
            isolatedCaseCount: 2,
            diagnostics: [syntheticDiagnostic()],
            props: { from: { port: "left" }, to: { port: "bottom" } },
          },
        ],
        strength: 2,
      }),
    ).toThrow(InvalidRejectionCertificateError);
  });

  it("rejects a rejection certificate with an empty diagnostics list", () => {
    const spec = buildLinePortCounterexampleSpec();
    expect(() =>
      certifyCoverage({
        specs: [
          { id: spec.id, declaration: spec.declaration, model: spec.model },
        ],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: spec.id,
            declaration: spec.declaration,
            isolatedCaseCount: 1,
            diagnostics: [],
            props: { from: { port: "left" }, to: { port: "bottom" } },
          },
        ],
        strength: 2,
      }),
    ).toThrow(InvalidRejectionCertificateError);
  });
});

describe("single-property perturbation oracle", () => {
  it("flags a resolve stage that silently drops shape style.opacity", async () => {
    const probe = buildPerturbationProbes().find(
      (candidate) => candidate.id === "shape:style.opacity",
    );
    expect(probe).toBeDefined();
    const bindings = createOracleStageBindings();
    const baseDocument = composeSingle(probe!.base());
    let error: unknown;
    try {
      await runPerturbationOracle([probe!], {
        resolveStage: async () => bindings.resolveStage(baseDocument),
        emitStage: async (resolution, options) =>
          bindings.emitStage(resolution, options),
        observeStage: async (resolution) => bindings.observeStage(resolution),
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(SilentParameterSwallowingError);
    const failure = (error as SilentParameterSwallowingError).failures[0]!;
    expect(failure.declaration).toBe("shape");
    expect(failure.path).toBe("style.opacity");
    expect(failure.reason).toContain("neither threw BuildError");
  });

  it("flags a resolve stage that silently drops block-mode flexDirection", async () => {
    const probe = buildPerturbationProbes().find(
      (candidate) => candidate.id === "box-block:style.flexDirection",
    );
    expect(probe).toBeDefined();
    const bindings = createOracleStageBindings();
    const baseDocument = composeSingle(probe!.base());
    let error: unknown;
    try {
      await runPerturbationOracle([probe!], {
        resolveStage: async () => bindings.resolveStage(baseDocument),
        emitStage: async (resolution, options) =>
          bindings.emitStage(resolution, options),
        observeStage: async (resolution) => bindings.observeStage(resolution),
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(SilentParameterSwallowingError);
    const failure = (error as SilentParameterSwallowingError).failures[0]!;
    expect(failure.declaration).toBe("box");
    expect(failure.path).toBe("style.flexDirection");
  });
});

describe("covering array", () => {
  it("is deterministic and complete for every three-way tuple", () => {
    const parameters = Array.from({ length: 6 }, (_, index) => ({
      path: `p${index}`,
      values: Array.from({ length: (index % 3) + 2 }, (_, value) => value),
    }));
    const first = generateCoveringArrayPlan(parameters, 3);
    const second = generateCoveringArrayPlan(parameters, 3);
    expect(first.rows).toEqual(second.rows);

    const seen = new Set<string>();
    for (const row of first.rows) {
      for (let a = 0; a < parameters.length; a += 1) {
        for (let b = a + 1; b < parameters.length; b += 1) {
          for (let c = b + 1; c < parameters.length; c += 1) {
            seen.add(`${a}:${row[a]}|${b}:${row[b]}|${c}:${row[c]}`);
          }
        }
      }
    }
    let expected = 0;
    for (let a = 0; a < parameters.length; a += 1) {
      for (let b = a + 1; b < parameters.length; b += 1) {
        for (let c = b + 1; c < parameters.length; c += 1) {
          expected +=
            parameters[a]!.values.length *
            parameters[b]!.values.length *
            parameters[c]!.values.length;
        }
      }
    }
    expect(seen.size).toBe(expected);
  });

  it("returns a Cartesian product when strength exceeds the parameter count", () => {
    const plan = generateCoveringArrayPlan<string | number>(
      [
        { path: "a", values: ["x", "y"] },
        { path: "b", values: [1, 2, 3] },
      ],
      4,
    );
    expect(plan.rows).toHaveLength(6);
    expect(new Set(plan.rows.map((row) => row.join(","))).size).toBe(6);
    expect(plan.rows.every((row) => row.length === 2)).toBe(true);
  });
});
