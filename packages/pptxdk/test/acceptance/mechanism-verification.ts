import assert from "node:assert/strict";

import {
  CommonNode,
  SlideLayoutContainer,
  SlideMasterContainer,
  type Resolution,
} from "@officedk/pptxdk";
import type { CodegenResult } from "@officedk/pptxdk";
import {
  createCodegen,
  type NativeMechanismDefinition,
  type OfficialCapabilityModules,
} from "@officedk/pptxdk/capabilities";

import {
  officialCapabilityModules,
  runCapabilityScenario,
  type CapabilityScenario,
  type NativeRoundtripAssertContext,
  type ScenarioExecutionResult,
  type StageCounters,
} from "./acceptance-runner.ts";
import type { PreviewResult } from "./adapters.ts";
import { audioMechanismVerifications } from "./capabilities/audio/test/mechanisms.ts";
import { chartMechanismVerifications } from "./capabilities/chart/test/mechanisms.ts";
import { commentMechanismVerifications } from "./capabilities/comment/test/mechanisms.tsx";
import { groupMechanismVerifications } from "./capabilities/group/test/mechanisms.ts";
import { imageMechanismVerifications } from "./capabilities/image/test/mechanisms.ts";
import { lineMechanismVerifications } from "./capabilities/line/test/mechanisms.ts";
import { footerPlaceholderMechanismVerifications } from "./capabilities/masters/test/footer-mechanisms.ts";
import { masterOwnershipVerifications } from "./capabilities/masters/test/master-layout-mechanisms.ts";
import { printHeaderFooterMechanismVerifications } from "./capabilities/masters/test/print-footer-mechanism.ts";
import { masterSharedCanvasMechanismVerifications } from "./capabilities/masters/test/shared-canvas-mechanisms.ts";
import { themeMechanismVerifications } from "./capabilities/masters/test/theme-mechanisms.ts";
import { motionMechanismVerifications } from "./capabilities/motion/test/mechanisms.ts";
import { notesMechanismVerifications } from "./capabilities/notes/test/mechanisms.ts";
import { placeholderMechanismVerifications } from "./capabilities/placeholder/test/mechanisms.ts";
import { shapeMechanismVerifications } from "./capabilities/shape/test/mechanisms.ts";
import { slideBackgroundMechanismVerifications } from "./capabilities/slide-background/test/mechanisms.ts";
import { tableMechanismVerifications } from "./capabilities/table/test/mechanisms.ts";
import { textMechanismVerifications } from "./capabilities/text/test/mechanisms.ts";
import { transitionMechanismVerifications } from "./capabilities/transition/test/mechanisms.ts";
import { videoMechanismVerifications } from "./capabilities/video/test/mechanisms.ts";
import {
  verifyBatchGeneratedSourcesAndRelocatedRebuilds,
  type BatchCodegenCase,
} from "./codegen-batch-acceptance.ts";

export type ExtractMechanisms<Modules extends readonly unknown[]> =
  Modules[number] extends infer M
    ? M extends { readonly mechanisms?: readonly (infer D)[] | undefined }
      ? Extract<D, NativeMechanismDefinition>
      : never
    : never;

export type ProductionMechanism = ExtractMechanisms<OfficialCapabilityModules>;
export type ProductionMechanismKey = ProductionMechanism["key"];

/** Extract the public mechanism definition for one literal key from the official capability tuple. */
export type MechanismByKey<K extends ProductionMechanismKey> = Extract<
  ProductionMechanism,
  { readonly key: K }
>;

export type MechanismVerificationEntry<M extends NativeMechanismDefinition> =
  M extends { readonly role: "canvas" }
    ? {
        readonly scenario: CapabilityScenario;
        assertNative(ctx: NativeRoundtripAssertContext): void | Promise<void>;
        assertPaint(ctx: {
          readonly initial: PreviewResult;
          readonly roundtrip: PreviewResult;
          readonly initialResolution: Resolution;
          readonly roundtripResolution: Resolution;
        }): void | Promise<void>;
      }
    : M extends { readonly role: "show" }
      ? {
          readonly scenario: CapabilityScenario;
          assertNative(ctx: NativeRoundtripAssertContext): void | Promise<void>;
          readonly assertPaint?: never;
        }
      : never;

export type ExhaustiveMechanismVerificationMap<
  M extends NativeMechanismDefinition = ProductionMechanism,
> = {
  readonly [K in M["key"]]: MechanismVerificationEntry<
    Extract<M, { readonly key: K }>
  >;
};

export const productionMechanismVerifications: ExhaustiveMechanismVerificationMap =
  {
    ...shapeMechanismVerifications,
    ...groupMechanismVerifications,
    ...textMechanismVerifications,
    ...imageMechanismVerifications,
    ...videoMechanismVerifications,
    ...audioMechanismVerifications,
    ...lineMechanismVerifications,
    ...tableMechanismVerifications,
    ...chartMechanismVerifications,
    ...masterOwnershipVerifications,
    ...themeMechanismVerifications,
    ...masterSharedCanvasMechanismVerifications,
    ...footerPlaceholderMechanismVerifications,
    ...printHeaderFooterMechanismVerifications,
    ...slideBackgroundMechanismVerifications,
    ...placeholderMechanismVerifications,
    ...notesMechanismVerifications,
    ...commentMechanismVerifications,
    ...transitionMechanismVerifications,
    ...motionMechanismVerifications,
  } satisfies Record<
    string,
    MechanismVerificationEntry<NativeMechanismDefinition>
  >;

const generateProductionSource = createCodegen(officialCapabilityModules);

/**
 * The verification map is assembled from per-capability modules while runtime capabilities are
 * selected by name. Compare both directions so adding or removing a native mechanism without
 * wiring its exhaustive verification fails here, and keep the canvas/show direction contract.
 */
function assertMechanismVerificationCoverage(): void {
  const mechanisms = new Map<string, NativeMechanismDefinition>();
  for (const module of officialCapabilityModules) {
    for (const mechanism of module.mechanisms ?? []) {
      assert.equal(
        mechanisms.get(mechanism.key),
        undefined,
        `Duplicate native mechanism key ${mechanism.key}`,
      );
      mechanisms.set(mechanism.key, mechanism);
    }
  }

  assert.deepEqual(
    Object.keys(productionMechanismVerifications).sort(),
    [...mechanisms.keys()].sort(),
    "Production mechanism verification map must cover exactly the assembled official mechanisms",
  );

  for (const [key, entry] of Object.entries(productionMechanismVerifications)) {
    const mechanism = mechanisms.get(key)!;
    const hasPaint = "assertPaint" in entry && entry.assertPaint !== undefined;
    if (mechanism.role === "canvas") {
      assert.equal(
        hasPaint,
        true,
        `${key} canvas verification requires assertPaint`,
      );
    } else {
      assert.equal(
        hasPaint,
        false,
        `${key} show verification must not define assertPaint`,
      );
    }
  }
}

function collectDocumentExpectations(doc: CommonNode): {
  readonly masterCount: number;
  readonly layoutCount: number;
  readonly slideCount: number;
  readonly sectionNames: readonly string[];
  readonly nodeIds: readonly string[];
  readonly declarationCounts: ReadonlyMap<string, number>;
} {
  let masterCount = 0;
  let layoutCount = 0;
  let slideCount = 0;
  const sectionNames: string[] = [];
  const nodeIds: string[] = [];
  const declarationCounts = new Map<string, number>();

  const visitTree = (node: CommonNode): void => {
    if (node.id !== undefined) {
      nodeIds.push(node.id);
    }
    if (
      node.type !== "deck" &&
      node.type !== "slide-master" &&
      node.type !== "slide-layout" &&
      node.type !== "section" &&
      node.type !== "slide"
    ) {
      declarationCounts.set(
        node.type,
        (declarationCounts.get(node.type) ?? 0) + 1,
      );
    }
    for (const child of node.children) {
      if (child instanceof CommonNode) {
        visitTree(child);
      }
    }
  };

  for (const child of doc.children) {
    if (!(child instanceof CommonNode)) continue;
    if (child instanceof SlideMasterContainer) {
      masterCount += 1;
      layoutCount += child.layouts.length;
      if (child.id !== undefined) nodeIds.push(child.id);
      for (const mChild of child.children) {
        if (mChild instanceof SlideLayoutContainer) {
          if (mChild.id !== undefined) nodeIds.push(mChild.id);
          for (const lChild of mChild.children) {
            if (lChild instanceof CommonNode) visitTree(lChild);
          }
        } else if (mChild instanceof CommonNode) {
          visitTree(mChild);
        }
      }
      continue;
    }
    if (child.type === "section") {
      sectionNames.push(
        typeof child.props["name"] === "string" ? child.props["name"] : "",
      );
      for (const secChild of child.children) {
        if (secChild instanceof CommonNode && secChild.type === "slide") {
          slideCount += 1;
          visitTree(secChild);
        }
      }
      continue;
    }
    if (child.type === "slide") {
      slideCount += 1;
      visitTree(child);
    }
  }

  return {
    masterCount,
    layoutCount,
    slideCount,
    sectionNames,
    nodeIds,
    declarationCounts,
  };
}

const vanillaCalleeByKind: Readonly<Record<string, RegExp>> = {
  box: /\bbox\(/gu,
  cell: /\bcell\(/gu,
  chart: /\bchart\(/gu,
  comment: /\bcomment\(/gu,
  group: /\bgroup\(/gu,
  image: /\bimage\(/gu,
  line: /\bline\(/gu,
  "motion-scope": /\bmotionScope\(/gu,
  "motion-step": /\bstep\(/gu,
  notes: /\bnotes\(/gu,
  paragraph: /\bparagraph\(/gu,
  placeholder: /\bplaceholder\(/gu,
  row: /\brow\(/gu,
  shape: /\bshape\(/gu,
  "slide-number": /\bslideNumber\(/gu,
  "date-time": /\bdateTime\(/gu,
  span: /\bspan\(/gu,
  sub: /\bsub\(/gu,
  sup: /\bsup\(/gu,
  table: /\btable\(/gu,
  text: /\btext\(/gu,
  video: /\bvideo\(/gu,
  audio: /\baudio\(/gu,
};

const reactTagByKind: Readonly<Record<string, RegExp>> = {
  box: /<Box[\s>]/gu,
  cell: /<Cell[\s>]/gu,
  chart: /<Chart[\s>]/gu,
  comment: /<Comment[\s>]/gu,
  group: /<Group[\s>]/gu,
  image: /<Image[\s>]/gu,
  line: /<Line[\s/>]/gu,
  "motion-scope": /<MotionScope[\s>]/gu,
  "motion-step": /<Step[\s>]/gu,
  notes: /<Notes[\s>]/gu,
  paragraph: /<P[\s>]/gu,
  placeholder: /<Placeholder[\s>]/gu,
  row: /<Row[\s>]/gu,
  shape: /<Shape[\s/>]/gu,
  "slide-number": /<SlideNumber[\s/>]/gu,
  "date-time": /<DateTime[\s/>]/gu,
  span: /<Span[\s>]/gu,
  sub: /<Sub[\s>]/gu,
  sup: /<Sup[\s>]/gu,
  table: /<Table[\s>]/gu,
  text: /<Text[\s>]/gu,
  video: /<Video[\s/>]/gu,
  audio: /<Audio[\s/>]/gu,
};

function assertGeneratedSourceNonEmptyAndComplete(
  scenarioId: string,
  originLabel: string,
  doc: CommonNode,
  result: CodegenResult,
): void {
  const source = result.files[result.entry];
  assert.equal(
    typeof source,
    "string",
    `${scenarioId} (${originLabel}:${result.target}) missing string entry ${result.entry}`,
  );
  const sourceText = source as string;
  assert.ok(
    sourceText.trim().length > 0,
    `${scenarioId} (${originLabel}:${result.target}) generated empty source`,
  );

  const summary = collectDocumentExpectations(doc);
  const countMatches = (pattern: RegExp): number =>
    sourceText.match(pattern)?.length ?? 0;

  if (result.target === "vanilla") {
    assert.equal(
      countMatches(/\bslideMaster\(/gu),
      summary.masterCount,
      `${scenarioId} (${originLabel}:vanilla) master count mismatch`,
    );
    assert.equal(
      countMatches(/\bdefineSlideLayout\(/gu),
      summary.layoutCount,
      `${scenarioId} (${originLabel}:vanilla) layout count mismatch`,
    );
    assert.equal(
      countMatches(/\bslide\(/gu),
      summary.slideCount,
      `${scenarioId} (${originLabel}:vanilla) slide count mismatch`,
    );
    assert.equal(
      countMatches(/\bsection\(/gu),
      summary.sectionNames.length,
      `${scenarioId} (${originLabel}:vanilla) section count mismatch`,
    );
  } else {
    assert.equal(
      countMatches(/<SlideMaster[\s>]/gu),
      summary.masterCount,
      `${scenarioId} (${originLabel}:react) SlideMaster count mismatch`,
    );
    assert.equal(
      countMatches(/\bdefineSlideLayout\(/gu),
      summary.layoutCount,
      `${scenarioId} (${originLabel}:react) layout count mismatch`,
    );
    assert.equal(
      countMatches(/<Slide[\s>]/gu),
      summary.slideCount,
      `${scenarioId} (${originLabel}:react) Slide count mismatch`,
    );
    assert.equal(
      countMatches(/<Section[\s>]/gu),
      summary.sectionNames.length,
      `${scenarioId} (${originLabel}:react) Section count mismatch`,
    );
  }

  const kindPatterns =
    result.target === "vanilla" ? vanillaCalleeByKind : reactTagByKind;
  for (const [kind, count] of summary.declarationCounts) {
    const pattern = kindPatterns[kind];
    assert.ok(
      pattern !== undefined,
      `${scenarioId} (${originLabel}:${result.target}) missing matcher for declaration ${kind}`,
    );
    assert.ok(
      countMatches(pattern) >= count,
      `${scenarioId} (${originLabel}:${result.target}) omitted ${kind} declarations: expected >= ${count}, got ${countMatches(pattern)}`,
    );
  }

  for (const id of summary.nodeIds) {
    assert.ok(
      sourceText.includes(JSON.stringify(id)),
      `${scenarioId} (${originLabel}:${result.target}) omitted id ${id}`,
    );
  }

  for (const name of summary.sectionNames) {
    assert.ok(
      sourceText.includes(JSON.stringify(name)),
      `${scenarioId} (${originLabel}:${result.target}) omitted section ${name}`,
    );
  }

  const assetsSource = result.files["assets.ts"];
  if (assetsSource !== undefined) {
    assert.equal(
      typeof assetsSource,
      "string",
      `${scenarioId} (${originLabel}:${result.target}) assets.ts must be a string`,
    );
    assert.ok(
      sourceText.includes('from "./assets.ts"'),
      `${scenarioId} (${originLabel}:${result.target}) entry must import ./assets.ts`,
    );
    assert.ok(
      !sourceText.includes("node:fs"),
      `${scenarioId} (${originLabel}:${result.target}) entry must not import node:fs`,
    );
  }

  for (const [relPath, content] of Object.entries(result.files)) {
    if (relPath === result.entry || relPath === "assets.ts") continue;
    assert.ok(
      content instanceof Uint8Array && content.byteLength > 0,
      `${scenarioId} (${originLabel}:${result.target}) asset ${relPath} must be non-empty Uint8Array`,
    );
    assert.ok(
      typeof assetsSource === "string" && assetsSource.includes(`./${relPath}`),
      `${scenarioId} (${originLabel}:${result.target}) asset ${relPath} is unreferenced in assets.ts`,
    );
  }
}

/**
 * Runs every mechanism verification entry, executing each unique scenario once
 * and sharing its read-only initial and pure-file roundtrip artifacts across assertions.
 */
export async function runProductionMechanismVerifications(
  options: { readonly counters?: StageCounters } = {},
): Promise<{
  readonly codegenScenarioCount: number;
  readonly nodeTypecheckedCaseCount: number;
  readonly webTypecheckedCaseCount: number;
  readonly typecheckedCaseCount: number;
  readonly nodeRelocatedRebuildCount: number;
  readonly webRelocatedRebuildCount: number;
  readonly relocatedRebuildCount: number;
}> {
  assertMechanismVerificationCoverage();
  const entries = Object.entries(productionMechanismVerifications);
  const cachedExecutions = new Map<
    CapabilityScenario,
    Promise<ScenarioExecutionResult>
  >();
  const checkedCodegenScenarios = new Set<CapabilityScenario>();
  const batchCases: BatchCodegenCase[] = [];

  for (const [, entry] of entries) {
    let executionPromise = cachedExecutions.get(entry.scenario);
    if (executionPromise === undefined) {
      executionPromise = runCapabilityScenario(entry.scenario, options);
      cachedExecutions.set(entry.scenario, executionPromise);
    }

    const execution = await executionPromise;
    await entry.assertNative({
      stage: "initial",
      pptx: execution.primary.pptx,
      validation: execution.primary.validation,
      report: execution.primary.report,
      openEditableDocument: () => execution.openEditableRoundtripDocument(),
    });
    await entry.assertNative({
      stage: "roundtrip",
      pptx: execution.roundtrip.pptx,
      validation: execution.roundtrip.validation,
      report: execution.roundtrip.report,
      importedDocument: execution.roundtrip.importedDocument,
      openEditableDocument: () => execution.openEditableRoundtripDocument(),
    });
    if ("assertPaint" in entry && entry.assertPaint !== undefined) {
      await entry.assertPaint({
        initial: execution.primary.preview,
        roundtrip: execution.roundtrip.preview,
        initialResolution: execution.primary.resolution,
        roundtripResolution: execution.roundtrip.resolution,
      });
    }

    if (
      entry.scenario.kind !== "rejection" &&
      !checkedCodegenScenarios.has(entry.scenario)
    ) {
      checkedCodegenScenarios.add(entry.scenario);
      for (const [originLabel, doc] of [
        ["direct", execution.document.document],
        ["roundtrip-imported", execution.roundtrip.importedDocument],
      ] as const) {
        for (const target of ["vanilla", "react"] as const) {
          const generated = generateProductionSource(doc, { target });
          assertGeneratedSourceNonEmptyAndComplete(
            entry.scenario.id,
            originLabel,
            doc,
            generated,
          );
          batchCases.push({
            scenarioId: entry.scenario.id,
            originLabel,
            runtime: "node",
            result: generated,
            assertRebuilt: entry.scenario.assertRelocatedRebuild,
          });

          const webGenerated = generateProductionSource(doc, {
            target,
            runtime: "web",
          });
          if ("assets.ts" in generated.files) {
            assertGeneratedSourceNonEmptyAndComplete(
              entry.scenario.id,
              originLabel,
              doc,
              webGenerated,
            );
            assert.equal(
              webGenerated.files[webGenerated.entry],
              generated.files[generated.entry],
              `${entry.scenario.id} (${originLabel}:${target}) entry must be identical across node and web`,
            );
            const webAssets = webGenerated.files["assets.ts"];
            assert.ok(
              typeof webAssets === "string" &&
                !webAssets.includes("node:fs") &&
                webAssets.includes("fetch("),
              `${entry.scenario.id} (${originLabel}:${target}) web assets.ts must use fetch without node:fs`,
            );
            batchCases.push({
              scenarioId: entry.scenario.id,
              originLabel,
              runtime: "web",
              result: webGenerated,
              assertRebuilt: entry.scenario.assertRelocatedRebuild,
            });
          } else {
            assert.deepEqual(
              webGenerated,
              generated,
              `${entry.scenario.id} (${originLabel}:${target}) assetless output must be identical across node and web`,
            );
          }
        }
      }
    }
  }

  const representativeScenarioIds = [
    "mechanism-text-box-roundtrip",
    "mechanism-image-roundtrip",
    "mechanism-legacy-comments-roundtrip",
    "mechanism-video-roundtrip",
    "mechanism-audio-roundtrip",
    "mechanism-video-placeholder-roundtrip",
    "mechanism-embedded-font-roundtrip",
    "mechanism-text-field-datetime-roundtrip",
    "mechanism-print-header-footer",
    "mechanism-master-layout-ownership",
    "mechanism-motion-roundtrip",
    "mechanism-chart-data-table-and-analysis",
    "mechanism-chart-combo-roundtrip",
    "mechanism-chart-date-axis-roundtrip",
    "mechanism-chart-bubble-roundtrip",
    "mechanism-table-roundtrip",
    "mechanism-slide-background-variants",
  ] as const;

  const batchSummary = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    batchCases,
    representativeScenarioIds,
  );

  const representativeSet = new Set<string>(representativeScenarioIds);
  const nodeTypecheckedCaseCount = batchCases.filter(
    (item) => (item.runtime ?? "node") === "node",
  ).length;
  const webTypecheckedCaseCount = batchCases.filter(
    (item) => item.runtime === "web",
  ).length;
  const nodeRelocatedRebuildCount = batchCases.filter(
    (item) =>
      item.originLabel === "direct" &&
      representativeSet.has(item.scenarioId) &&
      (item.runtime ?? "node") === "node",
  ).length;
  const webRelocatedRebuildCount = batchCases.filter(
    (item) =>
      item.originLabel === "direct" &&
      representativeSet.has(item.scenarioId) &&
      item.runtime === "web",
  ).length;

  return {
    codegenScenarioCount: checkedCodegenScenarios.size,
    nodeTypecheckedCaseCount,
    webTypecheckedCaseCount,
    typecheckedCaseCount: batchSummary.typecheckedCaseCount,
    nodeRelocatedRebuildCount,
    webRelocatedRebuildCount,
    relocatedRebuildCount: batchSummary.relocatedRebuildCount,
  };
}
