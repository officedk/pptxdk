import { BuildError, CommonNode, type BuildDiagnostic } from "@officedk/pptxdk";
import { shape, slide } from "@officedk/pptxdk/vanilla";
import { describe, expect, it } from "vitest";

import { extractPublicTypes } from "../public-type-extractor/extract-public-types.ts";
import {
  applyAssignments,
  buildLinePortCounterexampleSpec,
  buildPerturbationProbes,
  buildShapeFlipCounterexampleSpec,
  coverageSlotsForTarget,
  type GenerationSpec,
} from "./base-templates.ts";
import { composeCaseFragment } from "./case-helpers.ts";
import {
  CoverageCertificationError,
  InvalidRejectionCertificateError,
  certifyCoverage,
} from "./coverage-certifier.ts";
import { generateCoveringArrayPlan } from "./ipog.ts";
import {
  createDefaultOracleStages,
  createOracleStageBindings,
  runGenerativeOracle,
} from "./oracle-runner.ts";
import {
  SilentParameterSwallowingError,
  runPerturbationOracle,
  type PerturbationProbe,
} from "./perturbation-oracle.ts";

const surface = extractPublicTypes();

function syntheticDiagnostic(): BuildDiagnostic {
  return {
    code: "invalid-prop",
    path: "line",
    message: "synthetic rejection for certificate validation",
  } as unknown as BuildDiagnostic;
}

function rejectionTarget(
  spec: ReturnType<typeof buildLinePortCounterexampleSpec>,
) {
  return {
    specId: spec.id,
    declaration: spec.declaration,
    scope: ["from.port", "to.port"],
  };
}

describe("coverage certifier", () => {
  it("reports the exact missing pair after one carrier is removed", async () => {
    const spec = buildLinePortCounterexampleSpec();
    const result = await runGenerativeOracle([spec], 2);
    expect(result.verifiedDecks.length).toBeGreaterThan(0);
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
        surface,
        targets: [rejectionTarget(spec)],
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

  it("fails certification when a generated style.flipH value disappears", async () => {
    const spec = buildShapeFlipCounterexampleSpec();
    // Simulate a template that forgets to wire one public property: the coverage target still
    // declares it, but the generated nodes never receive it.
    const broken = {
      ...spec,
      build: (assignments: ReadonlyMap<string, unknown>, index: number) =>
        spec.build(
          new Map([...assignments].filter(([path]) => path !== "style.flipH")),
          index,
        ),
    };
    const result = await runGenerativeOracle([broken], 2);
    expect(result.verifiedDecks.length).toBeGreaterThan(0);

    let error: unknown;
    try {
      certifyCoverage({
        surface,
        targets: [spec.target],
        verifiedDecks: result.verifiedDecks,
        confirmedRejections: result.confirmedRejections,
        strength: 2,
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(CoverageCertificationError);
    expect(
      (error as CoverageCertificationError).missing.some((entry) =>
        entry.includes("style.flipH"),
      ),
    ).toBe(true);
  });

  it("rejects a rejection certificate that claims more than one isolated case", () => {
    const spec = buildLinePortCounterexampleSpec();
    expect(() =>
      certifyCoverage({
        surface,
        targets: [rejectionTarget(spec)],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: spec.id,
            declaration: spec.declaration,
            isolatedCaseCount: 2,
            diagnostics: [syntheticDiagnostic()],
            props: { from: { port: "left" }, to: { port: "bottom" } },
            variedSlots: [
              { path: "from.port", value: "left" },
              { path: "to.port", value: "bottom" },
            ],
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
        surface,
        targets: [rejectionTarget(spec)],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: spec.id,
            declaration: spec.declaration,
            isolatedCaseCount: 1,
            diagnostics: [],
            props: { from: { port: "left" }, to: { port: "bottom" } },
            variedSlots: [
              { path: "from.port", value: "left" },
              { path: "to.port", value: "bottom" },
            ],
          },
        ],
        strength: 2,
      }),
    ).toThrow(InvalidRejectionCertificateError);
  });

  it("rejects a registered target that derives zero discrete slots", () => {
    expect(() =>
      certifyCoverage({
        surface,
        targets: [
          {
            specId: "empty-target",
            declaration: "shape",
            scope: [],
          },
        ],
        verifiedDecks: [],
        confirmedRejections: [],
        strength: 2,
      }),
    ).toThrow(CoverageCertificationError);
  });

  it("rejects a rejection certificate that varies more than strength properties", () => {
    const spec = buildLinePortCounterexampleSpec();
    expect(() =>
      certifyCoverage({
        surface,
        targets: [
          {
            specId: spec.id,
            declaration: spec.declaration,
            scope: ["from", "to", "routing"],
          },
        ],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: spec.id,
            declaration: spec.declaration,
            isolatedCaseCount: 1,
            diagnostics: [syntheticDiagnostic()],
            props: {},
            variedSlots: [
              { path: "from.port", value: "left" },
              { path: "to.port", value: "bottom" },
              { path: "routing", value: "straight" },
            ],
          },
        ],
        strength: 2,
      }),
    ).toThrow(InvalidRejectionCertificateError);
  });
});

describe("binary oracle stage separation", () => {
  it("treats a BuildError from the import roundtrip as a failure, not a rejection", async () => {
    const spec = buildLinePortCounterexampleSpec();
    const real = createDefaultOracleStages();
    let roundtripPending = false;
    let error: unknown;
    try {
      await runGenerativeOracle([spec], 2, {
        stages: {
          ...real,
          importPptx: async (bytes) => {
            const imported = await real.importPptx(bytes);
            roundtripPending = true;
            return imported;
          },
          resolve: async (document) => {
            if (roundtripPending) {
              roundtripPending = false;
              throw new BuildError([syntheticDiagnostic()]);
            }
            return real.resolve(document);
          },
        },
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toContain("positive contract");
    expect((error as Error).message).toContain("synthetic rejection");
  });

  it("treats a non-missing-font paint error as a positive-contract failure", async () => {
    const spec = buildLinePortCounterexampleSpec();
    const real = createDefaultOracleStages();
    let error: unknown;
    try {
      await runGenerativeOracle([spec], 2, {
        stages: {
          ...real,
          paint: async () =>
            ({
              pages: [
                {
                  id: "slide-0",
                  page: 0,
                  nodes: [],
                  layouts: [],
                  placeholders: [],
                  errors: [
                    {
                      code: "preview-unsupported-capability",
                      path: "line[0]",
                      message: "synthetic capability crash",
                      capability: "line",
                    },
                  ],
                },
              ],
            }) as never,
        },
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toContain(
      "preview-unsupported-capability",
    );
    expect((error as Error).message).toContain("positive contract");
  });

  it("isolates minimal 2-way rejections under strength=3 without blaming a legal 3rd property", async () => {
    const target = {
      specId: "shape-stepwise-t3",
      declaration: "shape",
      scope: [
        "style.flipH",
        "style.flipV",
        "style.fontStyle",
        "style.fontWeight",
      ],
      layoutContext: "canvas" as const,
    };
    const slots = coverageSlotsForTarget(surface, target);
    const propsFor = (
      assignments: ReadonlyMap<string, unknown>,
      index: number,
    ): Record<string, unknown> =>
      applyAssignments(
        {
          id: `stepwise-shape-${index}`,
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 160,
            height: 90,
            background: "#2563EB",
            flipH: false,
            flipV: false,
            fontStyle: "normal",
            fontWeight: "normal",
          },
        },
        assignments,
      );
    const spec: GenerationSpec = {
      id: target.specId,
      declaration: target.declaration,
      capability: "shape",
      target,
      slots,
      singleton: false,
      propsFor,
      build(assignments, index) {
        const props = propsFor(assignments, index);
        return {
          props,
          masters: [],
          slides: [
            slide({ id: `stepwise-slide-${index}` }).append(
              shape(props as never),
            ),
          ],
          sections: [],
          deckProps: { width: 1280, height: 720 },
          summary: `stepwise ${index}`,
        };
      },
    };

    const real = createDefaultOracleStages();
    const hasMutuallyExclusivePair = (node: CommonNode): boolean => {
      if (node.type === "shape") {
        const style = node.props["style"] as
          | { readonly flipH?: boolean; readonly flipV?: boolean }
          | undefined;
        if (style?.flipH === true && style?.flipV === true) return true;
      }
      return node.children.some(
        (child) =>
          child instanceof CommonNode && hasMutuallyExclusivePair(child),
      );
    };

    const result = await runGenerativeOracle([spec], 3, {
      stages: {
        ...real,
        resolve: async (document) => {
          if (hasMutuallyExclusivePair(document)) {
            throw new BuildError([syntheticDiagnostic()]);
          }
          return real.resolve(document);
        },
      },
    });

    // Only the minimal mutually exclusive pair (flipH=true, flipV=true) may enter R;
    // legal 3rd/4th properties (fontStyle, fontWeight) must never be blamed in a 3-tuple.
    expect(result.confirmedRejections).toHaveLength(1);
    const rejection = result.confirmedRejections[0]!;
    expect(rejection.variedSlots).toEqual([
      { path: "style.flipH", value: true },
      { path: "style.flipV", value: true },
    ]);

    const certificate = certifyCoverage({
      surface,
      targets: [spec.target],
      verifiedDecks: result.verifiedDecks,
      confirmedRejections: result.confirmedRejections,
      strength: 3,
    });
    expect(certificate.theoretical).toBe(32);
    expect(certificate.observed).toBe(28);
    expect(certificate.rejected).toBe(4);
    expect(certificate.specs[0]?.missing).toBe(0);
  });
});

describe("single-property perturbation oracle", () => {
  it("flags a resolve stage that silently drops shape style.opacity", async () => {
    const probe = buildPerturbationProbes().find(
      (candidate) => candidate.id === "shape:style.opacity",
    );
    expect(probe).toBeDefined();
    const bindings = createOracleStageBindings();
    const baseDocument = composeCaseFragment(probe!.base());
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
    const baseDocument = composeCaseFragment(probe!.base());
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

  it("rejects one swallowed candidate when the sibling only throws BuildError", async () => {
    let error: unknown;
    try {
      await runPerturbationOracle([syntheticProbe([0.1, 0.2])], {
        resolveStage: async (document) => {
          const value = syntheticValue(document);
          if (value === 0.1) throw new BuildError([syntheticDiagnostic()]);
          return syntheticResolution();
        },
        emitStage: async () => new Uint8Array([1, 2, 3]),
        observeStage: async () => "stable projection",
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(SilentParameterSwallowingError);
    const failure = (error as SilentParameterSwallowingError).failures[0]!;
    expect(failure.reason).toContain("0.2");
    expect(failure.reason).toContain("neither threw BuildError");
  });

  it("rejects two swallowed candidates that are both identical to the baseline", async () => {
    let error: unknown;
    try {
      await runPerturbationOracle([syntheticProbe([0.1, 0.2])], {
        resolveStage: async () => syntheticResolution(),
        emitStage: async () => new Uint8Array([1, 2, 3]),
        observeStage: async () => "stable projection",
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(SilentParameterSwallowingError);
    const failure = (error as SilentParameterSwallowingError).failures[0]!;
    expect(failure.reason).toContain("2 non-default candidates");
  });
});

function syntheticProbe(candidates: readonly unknown[]): PerturbationProbe {
  const fragment = (value: number) => {
    const page = slide({ id: "synthetic-slide" }).append(
      shape({
        id: "synthetic-shape",
        style: {
          position: "absolute",
          left: 0,
          top: 0,
          width: 10,
          height: 10,
          opacity: value,
        },
      }),
    );
    return {
      props: { opacity: value },
      masters: [],
      slides: [page],
      sections: [],
      deckProps: { width: 1280, height: 720 },
      summary: `synthetic ${value}`,
    };
  };
  return {
    id: "synthetic:style.opacity",
    declaration: "shape",
    path: "style.opacity",
    candidates,
    base: () => fragment(0.9),
    perturb: (value) => fragment(value as number),
  };
}

function syntheticValue(document: CommonNode): number | undefined {
  const slideNode = document.children.find(
    (child): child is CommonNode =>
      child instanceof CommonNode && child.type === "slide",
  );
  const shapeNode = slideNode?.children.find(
    (child): child is CommonNode =>
      child instanceof CommonNode && child.type === "shape",
  );
  const style = shapeNode?.props["style"] as
    | { readonly opacity?: number }
    | undefined;
  return style?.opacity;
}

function syntheticResolution(): never {
  return {} as never;
}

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
