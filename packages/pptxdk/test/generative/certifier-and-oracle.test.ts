import { BuildError, CommonNode, type BuildDiagnostic } from "@officedk/pptxdk";
import { deck, shape, slide } from "@officedk/pptxdk/vanilla";
import { describe, expect, it } from "vitest";

import { extractPublicTypes } from "../public-type-extractor/extract-public-types.ts";
import type {
  PublicObjectNode,
  PublicTypeNode,
  PublicTypeSurface,
} from "../public-type-extractor/extract-public-types.ts";
import {
  applyAssignments,
  buildLinePortCounterexampleSpec,
  buildOmissionFragment,
  buildPerturbationProbes,
  buildShapeFlipCounterexampleSpec,
  type GenerationSpec,
} from "./base-templates.ts";
import { composeCaseFragment, sameBytes } from "./case-helpers.ts";
import {
  CoverageCertificationError,
  InvalidRejectionCertificateError,
  certifyCoverage,
  type VariedSlot,
} from "./coverage-certifier.ts";
import { generateCoveringArrayPlan } from "./ipog.ts";
import {
  createDefaultOracleStages,
  createEmitOptionVerifier,
  createOracleStageBindings,
  invokeRegisteredOptionBag,
  isolateMinimalRejection,
  runGenerativeOracle,
} from "./oracle-runner.ts";
import {
  LyingDefaultSynonymError,
  SilentParameterSwallowingError,
  runPerturbationOracle,
  type PerturbationProbe,
} from "./perturbation-oracle.ts";

const surface = extractPublicTypes();

function literalType(
  typeId: number,
  values: readonly string[],
): PublicTypeNode {
  return values.length === 1
    ? ({ kind: "literal", typeId, value: values[0]! } as const)
    : ({
        kind: "union",
        typeId,
        members: values.map((value, index) => ({
          kind: "literal" as const,
          typeId: typeId * 10 + index,
          value,
        })),
      } as const);
}

function objectOf(
  typeId: number,
  properties: Readonly<Record<string, PublicTypeNode>>,
): PublicObjectNode {
  return {
    kind: "object",
    typeId,
    properties: Object.entries(properties)
      .map(([name, type]) => ({ name, optional: false, type }))
      .sort((left, right) => left.name.localeCompare(right.name)),
  } as PublicObjectNode;
}

/** Minimal independent surface used by certifier counterexamples, decoupled from real templates. */
function syntheticSurface(
  declaration: string,
  props: PublicObjectNode,
  options: PublicTypeSurface["options"] = [],
): PublicTypeSurface {
  return {
    declarations: [
      {
        kind: declaration,
        capability: "line",
        vanilla: {
          entry: "vanilla",
          module: "vanilla",
          typeName: `${declaration}Props`,
          props,
        },
        roots: [],
      },
    ],
    options,
  };
}

const lineSurface = syntheticSurface(
  "line",
  objectOf(100, {
    id: { kind: "scalar", typeId: 109, scalar: "string" },
    from: objectOf(101, { port: literalType(102, ["left", "right"]) }),
    to: objectOf(103, { port: literalType(104, ["left", "right"]) }),
  }),
);

const shapeSurface = syntheticSurface(
  "shape",
  objectOf(200, {
    id: { kind: "scalar", typeId: 209, scalar: "string" },
    style: objectOf(201, {
      flipH: { kind: "scalar", typeId: 202, scalar: "boolean" },
    }),
  }),
);

const shapeStepwiseSurface = syntheticSurface(
  "shape",
  objectOf(300, {
    id: { kind: "scalar", typeId: 309, scalar: "string" },
    style: objectOf(301, {
      flipH: { kind: "scalar", typeId: 302, scalar: "boolean" },
      flipV: { kind: "scalar", typeId: 303, scalar: "boolean" },
      fontStyle: literalType(304, ["normal", "italic"]),
      fontWeight: literalType(305, ["normal", "bold"]),
    }),
  }),
);

function syntheticDiagnostic(): BuildDiagnostic {
  return {
    code: "invalid-prop",
    path: "line",
    message: "synthetic rejection for certificate validation",
  } as unknown as BuildDiagnostic;
}

function lineTarget() {
  return {
    specId: "line-ports",
    declaration: "line",
    rootPaths: ["from", "to"],
  };
}

describe("coverage certifier", () => {
  it("reports the missing target-only combination when the generator skips it", async () => {
    const spec = buildLinePortCounterexampleSpec();
    const fragment = spec.build(
      new Map([
        ["from.port", "right"],
        ["to.port", "right"],
      ]),
      0,
    );
    const targetId = fragment.targetId!;
    const document = deck(fragment.deckProps);
    document.append(...fragment.slides);

    let error: unknown;
    try {
      await certifyCoverage({
        surface: lineSurface,
        targets: [lineTarget()],
        verifiedDecks: [{ specId: spec.id, targetIds: [targetId], document }],
        confirmedRejections: [],
        strength: 2,
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(CoverageCertificationError);
    expect(
      (error as CoverageCertificationError).missing.some(
        (entry) =>
          entry.includes('from.port=string:"left"') &&
          entry.includes('to.port=string:"left"'),
      ),
    ).toBe(true);
  });

  it("fails certification when a generator drops an unexempted public property or value", async () => {
    const spec = buildShapeFlipCounterexampleSpec();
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
      await certifyCoverage({
        surface: shapeSurface,
        targets: [
          {
            specId: spec.id,
            declaration: "shape",
            rootPaths: ["style"],
          },
        ],
        verifiedDecks: result.verifiedDecks,
        confirmedRejections: [],
        strength: 1,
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

  it("fails surface completeness when an unexempted public declaration or *Options property is omitted", async () => {
    const surfaceWithUncoveredProp = syntheticSurface(
      "shape",
      objectOf(400, {
        id: { kind: "scalar", typeId: 401, scalar: "string" },
        style: objectOf(402, {
          flipH: { kind: "scalar", typeId: 403, scalar: "boolean" },
        }),
        untestedMode: literalType(404, ["fast", "accurate"]),
      }),
    );
    await expect(
      certifyCoverage({
        surface: surfaceWithUncoveredProp,
        targets: [
          {
            specId: "shape-only-style",
            declaration: "shape",
            rootPaths: ["style"],
          },
        ],
        verifiedDecks: [],
        confirmedRejections: [],
        strength: 1,
      }),
    ).rejects.toThrow(CoverageCertificationError);

    const surfaceWithOption = syntheticSurface(
      "shape",
      objectOf(410, {
        id: { kind: "scalar", typeId: 411, scalar: "string" },
        style: objectOf(412, {
          flipH: { kind: "scalar", typeId: 413, scalar: "boolean" },
        }),
      }),
      [
        {
          module: "root",
          typeName: "EmitOptions",
          type: objectOf(420, {
            embedFonts: literalType(421, ["subset", "full"]),
          }),
        },
      ],
    );
    await expect(
      certifyCoverage({
        surface: surfaceWithOption,
        targets: [
          {
            specId: "shape-style",
            declaration: "shape",
            rootPaths: ["style"],
          },
        ],
        optionTargets: [],
        verifiedDecks: [],
        confirmedRejections: [],
        strength: 1,
      }),
    ).rejects.toThrow(CoverageCertificationError);
  });

  it("fails surface completeness on unregistered or stale opaque exemptions", async () => {
    const surfaceWithOpaque = syntheticSurface(
      "shape",
      objectOf(430, {
        id: { kind: "scalar", typeId: 431, scalar: "string" },
        callbackHandle: {
          kind: "opaque",
          typeId: 432,
          handle: "FontProvider",
        },
      }),
    );
    await expect(
      certifyCoverage({
        surface: surfaceWithOpaque,
        targets: [{ specId: "shape-opaque", declaration: "shape" }],
        opaqueExemptions: [],
        verifiedDecks: [],
        confirmedRejections: [],
        strength: 1,
      }),
    ).rejects.toThrow(CoverageCertificationError);

    await expect(
      certifyCoverage({
        surface: shapeSurface,
        targets: [
          { specId: "shape-clean", declaration: "shape", rootPaths: ["style"] },
        ],
        opaqueExemptions: [
          {
            owner: "decl:shape",
            path: "staleHandle",
            handle: "FontProvider",
            reason: "stale exemption must fail red",
          },
        ],
        verifiedDecks: [],
        confirmedRejections: [],
        strength: 1,
      }),
    ).rejects.toThrow(CoverageCertificationError);
  });

  it("ignores a sibling node on the same slide that carries a property the target id node omits", async () => {
    const target = shape({
      id: "target-shape",
      style: { flipH: false } as never,
    });
    const sibling = shape({
      id: "helper-shape",
      style: { flipH: true } as never,
    });
    const document = deck({ width: 1280, height: 720 }).append(
      slide({ id: "slide" }).append(target, sibling),
    );
    let error: unknown;
    try {
      await certifyCoverage({
        surface: shapeSurface,
        targets: [
          {
            specId: "sibling-target",
            declaration: "shape",
            rootPaths: ["style.flipH"],
          },
        ],
        verifiedDecks: [
          { specId: "sibling-target", targetIds: ["target-shape"], document },
        ],
        confirmedRejections: [],
        strength: 1,
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(CoverageCertificationError);
    expect(
      (error as CoverageCertificationError).missing.some((entry) =>
        entry.includes("style.flipH=boolean:true"),
      ),
    ).toBe(true);
  });

  it("independently rejects a forged rejection certificate that does not raise BuildError in public resolve", async () => {
    const spec = buildLinePortCounterexampleSpec();
    let error: unknown;
    try {
      await certifyCoverage({
        surface: lineSurface,
        targets: [lineTarget()],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: spec.id,
            declaration: "line",
            isolatedCaseCount: 1,
            diagnostics: [syntheticDiagnostic()],
            variedSlots: [
              { path: "from.port", value: "right" },
              { path: "to.port", value: "left" },
            ],
          },
        ],
        strength: 2,
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(InvalidRejectionCertificateError);
    expect((error as Error).message).toContain("without raising BuildError");
  });

  it("rejects a forged rejection certificate that smuggles invalid props inside baseline contextProps", async () => {
    let error: unknown;
    try {
      await certifyCoverage({
        surface: shapeSurface,
        targets: [
          {
            specId: "poisoned-context",
            declaration: "shape",
            rootPaths: ["style"],
          },
        ],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: "poisoned-context",
            declaration: "shape",
            isolatedCaseCount: 1,
            diagnostics: [syntheticDiagnostic()],
            variedSlots: [{ path: "style.flipH", value: true }],
            contextProps: {
              id: "poisoned-shape",
              style: {
                position: "absolute",
                left: 40,
                top: 40,
                width: 120,
                height: 80,
                opacity: 99,
              },
            },
          },
        ],
        strength: 1,
      });
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(InvalidRejectionCertificateError);
    expect((error as Error).message).toContain(
      "minimal baseline without variedSlots failed resolve",
    );
  });

  it("rejects a forged *Options rejection certificate accepted by the public option entry point", async () => {
    const optionSurface = syntheticSurface(
      "shape",
      objectOf(450, {
        id: { kind: "scalar", typeId: 451, scalar: "string" },
        style: objectOf(452, {
          flipH: { kind: "scalar", typeId: 453, scalar: "boolean" },
        }),
      }),
      [
        {
          module: "root",
          typeName: "EmitOptions",
          type: objectOf(454, {
            embedFonts: literalType(455, ["subset", "full"]),
          }),
        },
      ],
    );
    await expect(
      certifyCoverage({
        surface: optionSurface,
        targets: [
          {
            specId: "shape-opt-guard",
            declaration: "shape",
            rootPaths: ["style"],
          },
        ],
        optionTargets: [
          {
            specId: "option:root:EmitOptions",
            module: "root",
            typeName: "EmitOptions",
          },
        ],
        verifiedDecks: [
          {
            specId: "shape-opt-guard",
            targetIds: ["s0", "s1"],
            document: deck({ width: 1280, height: 720 }).append(
              slide({ id: "opt-slide" }).append(
                shape({ id: "s0", style: { flipH: false } as never }),
                shape({ id: "s1", style: { flipH: true } as never }),
              ),
            ),
          },
        ],
        optionObservations: [],
        confirmedRejections: [],
        confirmedOptionRejections: [
          {
            specId: "option:root:EmitOptions",
            module: "root",
            typeName: "EmitOptions",
            isolatedCaseCount: 1,
            diagnostics: [syntheticDiagnostic()],
            variedSlots: [{ path: "embedFonts", value: "subset" }],
          },
        ],
        verifyEmitOption: createEmitOptionVerifier(),
        strength: 1,
      }),
    ).rejects.toThrow(InvalidRejectionCertificateError);
  });

  it("rejects a rejection certificate with an empty diagnostics list or non-isolated case count", async () => {
    await expect(
      certifyCoverage({
        surface: lineSurface,
        targets: [lineTarget()],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: "line-ports",
            declaration: "line",
            isolatedCaseCount: 1,
            diagnostics: [],
            variedSlots: [
              { path: "from.port", value: "left" },
              { path: "to.port", value: "right" },
            ],
          },
        ],
        strength: 2,
      }),
    ).rejects.toThrow(InvalidRejectionCertificateError);

    await expect(
      certifyCoverage({
        surface: lineSurface,
        targets: [lineTarget()],
        verifiedDecks: [],
        confirmedRejections: [
          {
            specId: "line-ports",
            declaration: "line",
            isolatedCaseCount: 2,
            diagnostics: [syntheticDiagnostic()],
            variedSlots: [
              { path: "from.port", value: "left" },
              { path: "to.port", value: "right" },
            ],
          },
        ],
        strength: 2,
      }),
    ).rejects.toThrow(InvalidRejectionCertificateError);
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
      rootPaths: ["style"],
      layoutContext: "canvas" as const,
    };
    const spec: GenerationSpec = {
      id: target.specId,
      declaration: target.declaration,
      capability: "shape",
      target,
      slots: [
        { path: "style.flipH", values: [false, true] },
        { path: "style.flipV", values: [false, true] },
        { path: "style.fontStyle", values: ["normal", "italic"] },
        { path: "style.fontWeight", values: ["normal", "bold"] },
      ],
      singleton: false,
      targetIdFor: (index) => `stepwise-shape-${index}`,
      propsFor: (assignments, index) => {
        const style: Record<string, unknown> = {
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
        };
        for (const [path, value] of assignments) {
          if (!path.startsWith("style.")) continue;
          style[path.slice("style.".length)] = value;
        }
        return { id: `stepwise-shape-${index}`, style };
      },
      build(assignments, index) {
        const props = this.propsFor(assignments, index);
        return {
          props,
          targetId: `stepwise-shape-${index}`,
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

    expect(result.confirmedRejections).toHaveLength(1);
    expect(result.confirmedRejections[0]!.variedSlots).toEqual([
      { path: "style.flipH", value: true },
      { path: "style.flipV", value: true },
    ]);

    // Real public resolve accepts flipH=true + flipV=true, so the independent certifier rejects the
    // synthetic rejection certificate.
    await expect(
      certifyCoverage({
        surface: shapeStepwiseSurface,
        targets: [spec.target],
        verifiedDecks: result.verifiedDecks,
        confirmedRejections: result.confirmedRejections,
        strength: 3,
      }),
    ).rejects.toThrow(InvalidRejectionCertificateError);
  });
});

describe("public option-bag dispatch", () => {
  it("throws for an unregistered option bag instead of recording a fake observation", async () => {
    let invoked = false;
    const invocations = {
      "root:BuildOptions": async () => {
        invoked = true;
      },
    };
    await expect(
      invokeRegisteredOptionBag(invocations, "root:UnknownOptions", {}),
    ).rejects.toThrow(
      'No public option-bag invocation registered for "root:UnknownOptions".',
    );
    expect(invoked).toBe(false);

    await invokeRegisteredOptionBag(invocations, "root:BuildOptions", {
      embedFonts: "subset",
    });
    expect(invoked).toBe(true);
  });

  it("attributes a rejection to the minimal single slot even beyond the requested strength", async () => {
    const slots: readonly VariedSlot[] = [
      { path: "embedFonts", value: "full" },
      { path: "first", value: 1 },
      { path: "second", value: 2 },
      { path: "third", value: 3 },
      { path: "target", value: "baselineOnly" },
    ];
    const attempted: string[][] = [];
    const isolated = await isolateMinimalRejection(slots, 2, async (subset) => {
      attempted.push(subset.map((slot) => slot.path));
      if (subset.some((slot) => slot.path === "target")) {
        throw new BuildError([syntheticDiagnostic()]);
      }
    });

    expect(isolated).toEqual([{ path: "target", value: "baselineOnly" }]);
    expect(attempted[0]).toEqual(["embedFonts"]);
    expect(attempted).toContainEqual(["target"]);
    expect(attempted).not.toContainEqual(["embedFonts", "target"]);
  });

  it("keeps a jointly required pair when neither slot rejects alone", async () => {
    const slots: readonly VariedSlot[] = [
      { path: "first", value: 1 },
      { path: "second", value: 2 },
      { path: "third", value: 3 },
      { path: "fourth", value: 4 },
    ];
    const isolated = await isolateMinimalRejection(slots, 2, async (subset) => {
      const paths = new Set(subset.map((slot) => slot.path));
      if (paths.has("third") && paths.has("fourth")) {
        throw new BuildError([syntheticDiagnostic()]);
      }
    });

    expect(isolated).toEqual([
      { path: "third", value: 3 },
      { path: "fourth", value: 4 },
    ]);
  });
});

describe("single-property perturbation oracle", () => {
  it("rebuilds the authored node when an omission baseline removes a base property", async () => {
    const baseProps = {
      id: "omission-shape",
      style: {
        position: "absolute",
        left: 40,
        top: 40,
        width: 120,
        height: 80,
        background: "#2563EB",
        opacity: 0.9,
      },
    };
    const spec: GenerationSpec = {
      id: "omission-opacity",
      declaration: "shape",
      capability: "shape",
      target: {
        specId: "omission-opacity",
        declaration: "shape",
        rootPaths: ["style"],
      },
      slots: [],
      singleton: false,
      targetIdFor: () => "omission-shape",
      propsFor: (assignments) => applyAssignments(baseProps, assignments),
      build(assignments, index) {
        const props = applyAssignments(baseProps, assignments);
        return {
          props,
          targetId: "omission-shape",
          masters: [],
          slides: [
            slide({ id: `omission-slide-${index}` }).append(
              shape(props as never),
            ),
          ],
          sections: [],
          deckProps: { width: 1280, height: 720 },
          summary: `omission ${index}`,
        };
      },
    };
    const base = spec.build(new Map(), 0);
    const omitted = buildOmissionFragment(spec, "style.opacity");

    const baseStyle = findNodePropsById(base.slides[0]!, "omission-shape")?.[
      "style"
    ] as { readonly opacity?: number } | undefined;
    const omittedStyle = findNodePropsById(
      omitted.slides[0]!,
      "omission-shape",
    )?.["style"] as { readonly opacity?: number } | undefined;
    expect(baseStyle?.opacity).toBe(0.9);
    expect(omittedStyle?.opacity).toBeUndefined();
    expect(
      (omitted.props["style"] as { readonly opacity?: number }).opacity,
    ).toBeUndefined();

    const bindings = createOracleStageBindings();
    const emit = async (fragment: typeof base): Promise<Uint8Array> =>
      bindings.emitStage(
        await bindings.resolveStage(composeCaseFragment(fragment)),
      );
    expect(sameBytes(await emit(base), await emit(omitted))).toBe(false);
  });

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
    expect((error as SilentParameterSwallowingError).failures[0]!.path).toBe(
      "style.flexDirection",
    );
  });

  it("fails a swallowed candidate even when a sibling candidate changes the artifact", async () => {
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
    expect(
      (error as SilentParameterSwallowingError).failures[0]!.reason,
    ).toContain("0.2");
  });

  it("accepts only an explicitly declared default synonym proven byte-identical to omission", async () => {
    const probe = syntheticProbe([0.1, 0.2]);
    const report = await runPerturbationOracle(
      [probe],
      {
        resolveStage: async () => syntheticResolution(),
        emitStage: async () => new Uint8Array([1, 2, 3]),
        observeStage: async () => "stable projection",
      },
      {
        defaultSynonyms: [
          { probeId: probe.id, path: probe.path, value: 0.1 },
          { probeId: probe.id, path: probe.path, value: 0.2 },
        ],
      },
    );
    expect(report.defaultSynonyms).toHaveLength(2);
  });

  it("rejects a forged default synonym whose explicit value changes the artifact", async () => {
    const probe = syntheticProbe([0.1, 0.2]);
    let error: unknown;
    try {
      await runPerturbationOracle(
        [probe],
        {
          resolveStage: async (document) =>
            ({ value: syntheticValue(document) }) as never,
          emitStage: async (resolution) =>
            new Uint8Array([
              1,
              2,
              Math.round(
                ((resolution as unknown as { value?: number }).value ?? 0) * 10,
              ),
            ]),
          observeStage: async (resolution) => JSON.stringify(resolution),
        },
        {
          defaultSynonyms: [
            { probeId: probe.id, path: probe.path, value: 0.2 },
          ],
        },
      );
    } catch (caught) {
      error = caught;
    }
    expect(error).toBeInstanceOf(LyingDefaultSynonymError);
  });

  it("rejects a default synonym whose omission baseline still defines the property", async () => {
    const nonOmittingProbe: PerturbationProbe = {
      ...syntheticProbe([0.1]),
      omit: () => syntheticProbe([0.1]).perturb(0.9),
    };
    await expect(
      runPerturbationOracle(
        [nonOmittingProbe],
        {
          resolveStage: async () => syntheticResolution(),
          emitStage: async () => new Uint8Array([1, 2, 3]),
          observeStage: async () => "stable projection",
        },
        {
          defaultSynonyms: [
            {
              probeId: nonOmittingProbe.id,
              path: nonOmittingProbe.path,
              value: 0.1,
            },
          ],
        },
      ),
    ).rejects.toThrow(LyingDefaultSynonymError);
  });

  it("extracts public surface once and reuses it across probes", () => {
    expect(extractPublicTypes()).toBe(surface);
  });
});

function syntheticProbe(candidates: readonly unknown[]): PerturbationProbe {
  const fragment = (value: number | undefined) => {
    const style = {
      position: "absolute" as const,
      left: 0,
      top: 0,
      width: 10,
      height: 10,
      ...(value === undefined ? {} : { opacity: value }),
    };
    const page = slide({ id: "synthetic-slide" }).append(
      shape({
        id: "synthetic-shape",
        style,
      }),
    );
    return {
      props: { style },
      targetId: "synthetic-shape",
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
    base: () => fragment(undefined),
    omit: () => fragment(undefined),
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

function findNodePropsById(
  node: CommonNode,
  id: string,
): Readonly<Record<string, unknown>> | undefined {
  if (node.props["id"] === id) return node.props;
  for (const child of node.children) {
    if (!(child instanceof CommonNode)) continue;
    const found = findNodePropsById(child, id);
    if (found !== undefined) return found;
  }
  return undefined;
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
