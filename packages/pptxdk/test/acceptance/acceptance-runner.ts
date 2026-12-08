import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import {
  emit,
  ImportError,
  type BuildReport,
  type CodegenResult,
  type CodegenTarget,
  type CommonNode,
  type EmitOptions,
  type FatalImportIssue,
  type ImportDiagnostic,
  type ImportReport,
  type ImportResult,
  type Resolution,
} from "@officedk/pptxdk";
import {
  createCodegen,
  createImporter,
  createResolver,
  officialCapabilityNames,
  selectCapabilities,
  type CapabilityModule,
} from "@officedk/pptxdk/capabilities";
import {
  validatePptx,
  type FileObject,
  type ValidationResult,
} from "@pptxdk/validation";
import type { ReactNode } from "react";

import {
  paint,
  type PreviewPageResult,
  type PreviewResult,
} from "./adapters.ts";
import { expandDocument } from "./adapters.ts";
import {
  verifyBatchGeneratedSourcesAndRelocatedRebuilds,
  type BatchCodegenCase,
} from "./codegen-batch-acceptance.ts";

const emuPerPx = 9525;
const expectedApplication = "pptxdk (https://github.com/officedk/pptxdk)";

export type AuthorKind = "jsx" | "document";

export type ScenarioAssertContext = {
  readonly author: AuthorKind;
  readonly resolution: Resolution;
  readonly pptx: Uint8Array;
  readonly preview: PreviewResult;
  readonly validation: ValidationResult;
};

export type StageCounters = {
  expandJsx: number;
  buildDocument: number;
  resolve: number;
  emit: number;
  paint: number;
  import: number;
  validate: number;
};

export type NativeRoundtripAssertContext = {
  readonly stage: "initial" | "roundtrip";
  readonly pptx: Uint8Array;
  readonly validation: ValidationResult;
  readonly report: BuildReport;
  /** Read-only imported document snapshot on `roundtrip` stage. Do NOT mutate in place. */
  readonly importedDocument?: CommonNode;
  /** Opens a fresh independent editable ImportResult from a detached copy of primary PPTX. */
  readonly openEditableDocument?: () => Promise<ImportResult>;
};

export type RoundtripRunOutput = {
  readonly importReport: ImportReport;
  /** Read-only imported document snapshot for pure file-recovery inspection. Do NOT mutate in place. */
  readonly importedDocument: CommonNode;
  readonly resolution: Resolution;
  readonly report: BuildReport;
  readonly pptx: Uint8Array;
  readonly preview: PreviewResult;
  readonly validation: ValidationResult;
};

export type ScenarioExecutionResult = {
  readonly scenarioId: string;
  readonly jsx: ScenarioRunOutput;
  readonly document: ScenarioRunOutput;
  /** Primary verified initial artifact (`jsx` run after dual-author equivalence passes). */
  readonly primary: ScenarioRunOutput;
  /** Single pure-file roundtrip artifact produced from `primary.pptx` with caller input bytes zeroed. */
  readonly roundtrip: RoundtripRunOutput;
  /** Tuple `[jsx, document]` preserved for callers iterating over both author entries. */
  readonly runs: readonly [ScenarioRunOutput, ScenarioRunOutput];
  /**
   * Produces a fresh, independent editable `ImportResult` from a detached copy of `primary.pptx`
   * (zeroing the temporary input buffer immediately) so edit/mutation assertions never pollute `roundtrip`.
   */
  readonly openEditableRoundtripDocument: () => Promise<ImportResult>;
};

export type CapabilityScenario = {
  readonly id: string;
  readonly capability: string;
  readonly description: string;
  readonly kind?: "positive" | "rejection";
  readonly visualCheckpoints: readonly string[];
  readonly nativeCheckpoints: readonly string[];
  readonly pages?: readonly number[];
  readonly emitOptions?: EmitOptions;
  jsx(): ReactNode;
  document(): CommonNode;
  assert(context: ScenarioAssertContext): void | Promise<void>;
  assertNative?(context: NativeRoundtripAssertContext): void | Promise<void>;
  readonly assertRelocatedRebuild?: (
    validation: ValidationResult,
    pptx: Uint8Array,
  ) => void;
};

export type CollectedScenarioArtifact = {
  readonly scenarioId: string;
  readonly author: AuthorKind;
  readonly page: number;
  readonly slideId: string;
  readonly svgPath?: string;
  readonly pptxPath: string;
};

export type ScenarioRunOutput = {
  readonly scenarioId: string;
  readonly author: AuthorKind;
  readonly document: CommonNode;
  readonly resolution: Resolution;
  readonly report: BuildReport;
  readonly pptx: Uint8Array;
  readonly preview: PreviewResult;
  readonly validation: ValidationResult;
  readonly artifacts: readonly CollectedScenarioArtifact[];
};

export const officialCapabilityModules: readonly CapabilityModule[] =
  Object.freeze(await selectCapabilities(officialCapabilityNames));
export const generateDocumentSource = createCodegen(officialCapabilityModules);
const resolveDocument = createResolver(officialCapabilityModules);
const importDocument = createImporter(officialCapabilityModules);

function summarizeFileObject(obj: FileObject): unknown {
  return {
    kind: obj.kind,
    name: obj.name,
    geometry: obj.geometry,
    boxEmu: obj.boxEmu,
    ...(obj.placeholder === undefined ? {} : { placeholder: obj.placeholder }),
    ...(obj.link === undefined ? {} : { link: obj.link }),
    ...(obj.crop === undefined ? {} : { crop: obj.crop }),
    ...(obj.text === undefined ? {} : { text: obj.text.text }),
    ...(obj.table === undefined
      ? {}
      : {
          table: {
            cells: obj.table.cells,
            merges: obj.table.merges,
            columnWidthsEmu: obj.table.columnWidthsEmu,
            rowHeightsEmu: obj.table.rowHeightsEmu,
          },
        }),
    ...(obj.chart === undefined
      ? {}
      : {
          chart: {
            types: obj.chart.types,
            series: obj.chart.series.map((s) => ({
              name: s.name,
              groupIndex: s.groupIndex,
              ...(s.categories === undefined
                ? {}
                : { categories: s.categories }),
              ...(s.values === undefined ? {} : { values: s.values }),
              ...(s.x === undefined ? {} : { x: s.x }),
              ...(s.y === undefined ? {} : { y: s.y }),
            })),
          },
        }),
    ...(obj.members === undefined
      ? {}
      : { members: obj.members.map(summarizeFileObject) }),
  };
}

export function assertNativeRoundtripEquivalence(
  scenarioId: string,
  initial: ValidationResult,
  roundtrip: ValidationResult,
): void {
  const label = `${scenarioId} roundtrip`;
  assert.equal(
    roundtrip.presentation.widthEmu,
    initial.presentation.widthEmu,
    `${label} widthEmu`,
  );
  assert.equal(
    roundtrip.presentation.heightEmu,
    initial.presentation.heightEmu,
    `${label} heightEmu`,
  );
  assert.deepEqual(
    roundtrip.presentation.sections,
    initial.presentation.sections,
    `${label} sections`,
  );
  assert.equal(
    roundtrip.masters?.length,
    initial.masters?.length,
    `${label} master count`,
  );
  for (let m = 0; m < (initial.masters?.length ?? 0); m += 1) {
    const im = initial.masters![m]!;
    const rm = roundtrip.masters![m]!;
    assert.equal(rm.name, im.name, `${label} master[${m}] name`);
    assert.equal(rm.preserve, im.preserve, `${label} master[${m}] preserve`);
    assert.deepEqual(rm.colorMap, im.colorMap, `${label} master[${m}] clrMap`);
    assert.equal(
      rm.background?.type,
      im.background?.type,
      `${label} master[${m}] background`,
    );
    assert.equal(
      rm.objects?.length,
      im.objects?.length,
      `${label} master[${m}] object count`,
    );
    assert.equal(
      rm.layouts.length,
      im.layouts.length,
      `${label} master[${m}] layout count`,
    );
    for (let l = 0; l < im.layouts.length; l += 1) {
      const il = im.layouts[l]!;
      const rl = rm.layouts[l]!;
      assert.equal(rl.name, il.name, `${label} master[${m}] layout[${l}] name`);
      assert.equal(rl.type, il.type, `${label} master[${m}] layout[${l}] type`);
      assert.equal(
        rl.preserve,
        il.preserve,
        `${label} master[${m}] layout[${l}] preserve`,
      );
      assert.equal(
        rl.showMasterShapes,
        il.showMasterShapes,
        `${label} master[${m}] layout[${l}] showMasterShapes`,
      );
      assert.equal(
        rl.showMasterPlaceholderAnimations,
        il.showMasterPlaceholderAnimations,
        `${label} master[${m}] layout[${l}] showMasterPhAnim`,
      );
      assert.deepEqual(
        rl.transition,
        il.transition,
        `${label} master[${m}] layout[${l}] transition`,
      );
      assert.equal(
        rl.advanceAfterMs,
        il.advanceAfterMs,
        `${label} master[${m}] layout[${l}] advanceAfterMs`,
      );
      assert.equal(
        rl.objects?.length,
        il.objects?.length,
        `${label} master[${m}] layout[${l}] object count`,
      );
    }
  }

  assert.equal(
    roundtrip.slides.length,
    initial.slides.length,
    `${label} slide count`,
  );
  for (let s = 0; s < initial.slides.length; s += 1) {
    const is = initial.slides[s]!;
    const rs = roundtrip.slides[s]!;
    assert.equal(rs.id, is.id, `${label} slide[${s}] id`);
    assert.equal(rs.hidden, is.hidden, `${label} slide[${s}] hidden`);
    assert.equal(rs.section, is.section, `${label} slide[${s}] section`);
    assert.equal(
      rs.showMasterShapes,
      is.showMasterShapes,
      `${label} slide[${s}] showMasterShapes`,
    );
    assert.equal(
      rs.showMasterPlaceholderAnimations,
      is.showMasterPlaceholderAnimations,
      `${label} slide[${s}] showMasterPhAnim`,
    );
    assert.deepEqual(
      rs.transition,
      is.transition,
      `${label} slide[${s}] transition`,
    );
    assert.equal(
      rs.advanceAfterMs,
      is.advanceAfterMs,
      `${label} slide[${s}] advanceAfterMs`,
    );
    assert.equal(
      rs.notes?.text.text,
      is.notes?.text.text,
      `${label} slide[${s}] notes`,
    );
    assert.deepEqual(rs.comments, is.comments, `${label} slide[${s}] comments`);
    assert.equal(
      rs.background?.type,
      is.background?.type,
      `${label} slide[${s}] background`,
    );
    assert.deepEqual(
      rs.objects.map(summarizeFileObject),
      is.objects.map(summarizeFileObject),
      `${label} slide[${s}] objects`,
    );
    assert.equal(
      rs.animations?.length,
      is.animations?.length,
      `${label} slide[${s}] animations count`,
    );
  }
}

/** Executes the formal `import -> resolve -> emit -> paint -> validatePptx` pure-file roundtrip over an emitted PPTX. */
export async function runScenarioRoundtrip(
  pptx: Uint8Array,
  options: {
    readonly pages?: readonly number[];
    readonly emitOptions?: EmitOptions;
    readonly counters?: StageCounters;
  } = {},
): Promise<RoundtripRunOutput> {
  const detachedCopy = new Uint8Array(pptx);
  if (options.counters !== undefined) options.counters.import += 1;
  const pendingImport = importDocument(detachedCopy);
  // Immediately zero caller bytes to prove the imported document retains no buffer references.
  detachedCopy.fill(0);
  const imported = await pendingImport;

  const previewOptions =
    options.pages === undefined ? {} : { pages: options.pages };
  if (options.counters !== undefined) options.counters.resolve += 1;
  const resolution = await resolveDocument(imported.document);
  if (options.counters !== undefined) options.counters.emit += 1;
  const { pptx: reemittedPptx, report } = await emit(
    resolution,
    options.emitOptions,
  );
  if (options.counters !== undefined) options.counters.paint += 1;
  const { pages } = await paint(resolution, previewOptions);
  const preview: PreviewResult = Object.freeze({
    report: resolution.report,
    slides: resolution.slides,
    slide: (id: string) => resolution.slide(id),
    pages,
  });
  if (options.counters !== undefined) options.counters.validate += 1;
  const validation = await validatePptx(reemittedPptx);
  assert.deepEqual(
    validation.errors,
    [],
    "Roundtrip re-emitted PPTX validation failed",
  );
  assert.equal(
    validation.presentation.application,
    expectedApplication,
    "Roundtrip re-emitted PPTX must declare the pptxdk application identifier",
  );
  return {
    importReport: imported.report,
    importedDocument: imported.document,
    resolution,
    report,
    pptx: reemittedPptx,
    preview,
    validation,
  };
}

function parseSvgRootDimensions(
  svg: string,
  label: string,
): { readonly width: number; readonly height: number } {
  const openTag = /^<svg\b([^>]*)>/u.exec(svg.trimStart());
  assert.ok(openTag !== null, `${label} expected root <svg> element`);
  const attrs = openTag[1]!;
  const widthAttr = /\bwidth="([^"]+)"/u.exec(attrs);
  const heightAttr = /\bheight="([^"]+)"/u.exec(attrs);
  const viewBoxAttr = /\bviewBox="0 0 ([^\s"]+) ([^\s"]+)"/u.exec(attrs);
  assert.ok(widthAttr !== null, `${label} root <svg> missing width`);
  assert.ok(heightAttr !== null, `${label} root <svg> missing height`);
  assert.ok(viewBoxAttr !== null, `${label} root <svg> missing viewBox`);
  const width = Number(widthAttr[1]);
  const height = Number(heightAttr[1]);
  const viewBoxWidth = Number(viewBoxAttr[1]);
  const viewBoxHeight = Number(viewBoxAttr[2]);
  assert.ok(
    Number.isFinite(width) &&
      width > 0 &&
      Number.isFinite(height) &&
      height > 0,
    `${label} SVG dimensions must be positive numbers`,
  );
  assert.equal(
    viewBoxWidth,
    width,
    `${label} SVG viewBox width must match width`,
  );
  assert.equal(
    viewBoxHeight,
    height,
    `${label} SVG viewBox height must match height`,
  );
  return { width, height };
}

function assertPageOutput(
  page: PreviewPageResult,
  scenario: CapabilityScenario,
  expectedSize: { readonly width?: number; readonly height?: number },
  label: string,
): void {
  const isRejection = scenario.kind === "rejection";
  const hasError = page.errors.length > 0;

  assert.equal(
    "png" in page,
    false,
    `${label} cross-platform preview must omit png field`,
  );

  if (isRejection && hasError) {
    assert.equal(page.svg, undefined, `${label} failed page must omit svg`);
    for (const previewError of page.errors) {
      assert.notEqual(previewError.path.trim(), "", `${label} error path`);
      assert.notEqual(
        previewError.message.trim(),
        "",
        `${label} error message`,
      );
    }
    return;
  }

  if (!isRejection) {
    assert.deepEqual(
      page.errors,
      [],
      `${label} positive scenario must have zero preview errors`,
    );
  }

  assert.ok(
    typeof page.svg === "string" && page.svg.trim().length > 0,
    `${label} expected non-empty svg`,
  );
  const dimensions = parseSvgRootDimensions(page.svg, label);
  if (expectedSize.width !== undefined && expectedSize.height !== undefined) {
    assert.equal(
      Math.round(dimensions.width),
      expectedSize.width,
      `${label} SVG width must match slide width`,
    );
    assert.equal(
      Math.round(dimensions.height),
      expectedSize.height,
      `${label} SVG height must match slide height`,
    );
  }
}

function assertDualAuthorEquivalence(
  scenario: CapabilityScenario,
  jsxRun: ScenarioRunOutput,
  docRun: ScenarioRunOutput,
): void {
  assert.deepEqual(
    jsxRun.report,
    docRun.report,
    `${scenario.id} build report must match between jsx and document`,
  );
  assert.deepEqual(
    jsxRun.validation.presentation,
    docRun.validation.presentation,
    `${scenario.id} presentation file evidence must match between jsx and document`,
  );
  assert.deepEqual(
    jsxRun.validation.slides,
    docRun.validation.slides,
    `${scenario.id} slide file evidence must match between jsx and document`,
  );
  assert.equal(
    jsxRun.preview.pages.length,
    docRun.preview.pages.length,
    `${scenario.id} preview page count must match between jsx and document`,
  );
  for (let i = 0; i < jsxRun.preview.pages.length; i += 1) {
    const jsxPage = jsxRun.preview.pages[i]!;
    const docPage = docRun.preview.pages[i]!;
    const pageLabel = `${scenario.id} page ${jsxPage.page}`;
    assert.equal(jsxPage.page, docPage.page, `${pageLabel} page number`);
    assert.equal(jsxPage.id, docPage.id, `${pageLabel} slide id`);
    assert.deepEqual(jsxPage.errors, docPage.errors, `${pageLabel} errors`);
    assert.deepEqual(
      jsxPage.placeholders,
      docPage.placeholders,
      `${pageLabel} placeholders`,
    );
    assert.deepEqual(jsxPage.nodes, docPage.nodes, `${pageLabel} nodes`);
    assert.deepEqual(jsxPage.layouts, docPage.layouts, `${pageLabel} layouts`);
    assert.equal(jsxPage.svg, docPage.svg, `${pageLabel} svg`);
  }
}

function expectedSlidePixelSize(validation: ValidationResult): {
  readonly width?: number;
  readonly height?: number;
} {
  return {
    ...(validation.presentation.widthEmu === undefined
      ? {}
      : {
          width: Math.round(validation.presentation.widthEmu / emuPerPx),
        }),
    ...(validation.presentation.heightEmu === undefined
      ? {}
      : {
          height: Math.round(validation.presentation.heightEmu / emuPerPx),
        }),
  };
}

function assertPositiveRoundtripPageOutput(
  page: PreviewPageResult,
  roundtrip: RoundtripRunOutput,
  scenario: CapabilityScenario,
  expectedSize: { readonly width?: number; readonly height?: number },
  label: string,
): void {
  if (
    scenario.emitOptions?.embedFonts !== undefined ||
    page.errors.length === 0
  ) {
    assertPageOutput(page, scenario, expectedSize, label);
    return;
  }

  for (const previewError of page.errors) {
    assert.equal(
      previewError.code,
      "preview-missing-font",
      `${label} unexpected unembedded-font roundtrip preview error: ${JSON.stringify(previewError)}`,
    );
    assert.notEqual(
      previewError.path.trim(),
      "",
      `${label} error path must be non-empty`,
    );
  }
  assert.equal(
    "png" in page,
    false,
    `${label} unembedded-font page must omit png field`,
  );
  assert.equal(
    page.svg,
    undefined,
    `${label} unembedded-font page must omit svg`,
  );
  assert.ok(
    roundtrip.resolution.report.fonts.some((font) => !font.hasResource),
    `${label} expected unembedded font without resource on roundtrip resolution`,
  );
}

/**
 * Shared runner executing one capability-owned scenario across both real JSX and imperative
 * document authoring entries (solving once per entry for both emit and paint) plus a single
 * pure-file roundtrip whose read-only artifacts are shared by callers.
 */
export async function runCapabilityScenario(
  scenario: CapabilityScenario,
  options: {
    readonly outputDir?: string;
    readonly counters?: StageCounters;
  } = {},
): Promise<ScenarioExecutionResult> {
  const results: ScenarioRunOutput[] = [];
  const previewOptions =
    scenario.pages === undefined ? {} : { pages: scenario.pages };

  for (const author of ["jsx", "document"] as const) {
    let document: CommonNode;
    if (author === "jsx") {
      if (options.counters !== undefined) options.counters.expandJsx += 1;
      document = await expandDocument(scenario.jsx());
    } else {
      if (options.counters !== undefined) options.counters.buildDocument += 1;
      document = scenario.document();
    }
    if (options.counters !== undefined) options.counters.resolve += 1;
    const resolution = await resolveDocument(document);
    if (options.counters !== undefined) options.counters.emit += 1;
    const { pptx, report } = await emit(resolution, scenario.emitOptions);
    if (options.counters !== undefined) options.counters.paint += 1;
    const { pages } = await paint(resolution, previewOptions);
    const preview: PreviewResult = Object.freeze({
      report: resolution.report,
      slides: resolution.slides,
      slide: (id: string) => resolution.slide(id),
      pages,
    });

    if (options.counters !== undefined) options.counters.validate += 1;
    const validation = await validatePptx(pptx);
    assert.deepEqual(
      validation.errors,
      [],
      `${scenario.id} (${author}) PPTX validation failed`,
    );
    assert.equal(
      validation.presentation.application,
      expectedApplication,
      `${scenario.id} (${author}) PPTX must declare the pptxdk application identifier`,
    );

    const expectedSize = expectedSlidePixelSize(validation);
    for (const page of preview.pages) {
      assertPageOutput(
        page,
        scenario,
        expectedSize,
        `${scenario.id}:${author}:p${page.page}`,
      );
    }

    await scenario.assert({ author, resolution, pptx, preview, validation });

    const artifacts: CollectedScenarioArtifact[] = [];
    if (options.outputDir !== undefined) {
      const baseDir = join(options.outputDir, scenario.id, author);
      await mkdir(baseDir, { recursive: true });
      const pptxPath = join(baseDir, "deck.pptx");
      await writeFile(pptxPath, pptx);
      for (const page of preview.pages) {
        let svgPath: string | undefined;
        if (page.svg !== undefined) {
          svgPath = join(baseDir, `page-${page.page}-${page.id}.svg`);
          await writeFile(svgPath, page.svg);
        }
        artifacts.push({
          scenarioId: scenario.id,
          author,
          page: page.page,
          slideId: page.id,
          ...(svgPath === undefined ? {} : { svgPath }),
          pptxPath,
        });
      }
      await writeFile(
        join(baseDir, "summary.json"),
        JSON.stringify(
          {
            scenarioId: scenario.id,
            capability: scenario.capability,
            author,
            description: scenario.description,
            visualCheckpoints: scenario.visualCheckpoints,
            nativeCheckpoints: scenario.nativeCheckpoints,
            pages: preview.pages.map((page) => ({
              page: page.page,
              id: page.id,
              hasSvg: page.svg !== undefined,
              errors: page.errors,
              placeholders: page.placeholders,
              nodes: page.nodes.map((node) => ({
                id: node.id,
                authorId: node.authorId,
                kind: node.kind,
                box: node.box,
                bounds: node.bounds,
                path: node.path,
              })),
            })),
          },
          null,
          2,
        ),
      );
    }

    results.push({
      scenarioId: scenario.id,
      author,
      document,
      resolution,
      report,
      pptx,
      preview,
      validation,
      artifacts,
    });
  }

  const jsxRun = results[0]!;
  const docRun = results[1]!;
  assertDualAuthorEquivalence(scenario, jsxRun, docRun);

  const primary = jsxRun;
  const roundtrip = await runScenarioRoundtrip(primary.pptx, {
    ...(scenario.pages === undefined ? {} : { pages: scenario.pages }),
    ...(scenario.emitOptions === undefined
      ? {}
      : { emitOptions: scenario.emitOptions }),
    ...(options.counters === undefined ? {} : { counters: options.counters }),
  });

  if (scenario.kind !== "rejection") {
    assert.deepEqual(
      roundtrip.importReport.diagnostics,
      [],
      `${scenario.id} roundtrip import must have zero unexpected diagnostics`,
    );
    const roundtripExpectedSize = expectedSlidePixelSize(roundtrip.validation);
    for (const page of roundtrip.preview.pages) {
      assertPositiveRoundtripPageOutput(
        page,
        roundtrip,
        scenario,
        roundtripExpectedSize,
        `${scenario.id}:roundtrip:p${page.page}`,
      );
    }
    assertNativeRoundtripEquivalence(
      scenario.id,
      primary.validation,
      roundtrip.validation,
    );
  } else {
    assert.ok(
      roundtrip.importReport.diagnostics.every(
        (diag) =>
          diag.category === "corrupt-input" && diag.code === "corrupt-part",
      ),
      `${scenario.id} rejection roundtrip import reported unexpected diagnostics: ${JSON.stringify(roundtrip.importReport.diagnostics)}`,
    );
    const isolatedCorruptParts = roundtrip.importReport.diagnostics.length > 0;
    const roundtripExpectedSize = expectedSlidePixelSize(roundtrip.validation);
    for (const page of roundtrip.preview.pages) {
      assertPageOutput(
        page,
        scenario,
        roundtripExpectedSize,
        `${scenario.id}:roundtrip:p${page.page}`,
      );
    }
    if (!isolatedCorruptParts) {
      assert.equal(
        roundtrip.preview.pages.length,
        primary.preview.pages.length,
        `${scenario.id} rejection roundtrip page count`,
      );
      for (let i = 0; i < primary.preview.pages.length; i += 1) {
        const initPage = primary.preview.pages[i]!;
        const rtPage = roundtrip.preview.pages[i]!;
        const initHasError = initPage.errors.length > 0;
        const rtHasError = rtPage.errors.length > 0;
        const isPureFileUnembeddedFontOnly =
          !initHasError &&
          rtHasError &&
          scenario.emitOptions?.embedFonts === undefined &&
          rtPage.errors.length > 0 &&
          rtPage.errors.every(
            (previewError) => previewError.code === "preview-missing-font",
          ) &&
          roundtrip.resolution.report.fonts.some((font) => !font.hasResource);
        if (!isPureFileUnembeddedFontOnly) {
          assert.equal(
            rtHasError,
            initHasError,
            `${scenario.id} rejection roundtrip page ${rtPage.page} error state mismatch`,
          );
        }
      }
    }
  }

  const openEditableRoundtripDocument = async (): Promise<ImportResult> => {
    const copy = new Uint8Array(primary.pptx);
    const editable = importDocument(copy);
    copy.fill(0);
    return editable;
  };

  if (scenario.assertNative !== undefined) {
    await scenario.assertNative({
      stage: "initial",
      pptx: primary.pptx,
      validation: primary.validation,
      report: primary.report,
      openEditableDocument: openEditableRoundtripDocument,
    });
    await scenario.assertNative({
      stage: "roundtrip",
      pptx: roundtrip.pptx,
      validation: roundtrip.validation,
      report: roundtrip.report,
      importedDocument: roundtrip.importedDocument,
      openEditableDocument: openEditableRoundtripDocument,
    });
  }

  return {
    scenarioId: scenario.id,
    jsx: jsxRun,
    document: docRun,
    primary,
    roundtrip,
    runs: [jsxRun, docRun],
    openEditableRoundtripDocument,
  };
}

export const externalFixtureRoot = fileURLToPath(
  new URL("./fixtures/", import.meta.url),
);

type ImportDiagnosticCode = ImportDiagnostic["code"];

/**
 * Declares one diagnostic shape that must occur at least once (or exactly `exactCount` times).
 * Fields beyond `code` narrow the match to a specific part, element, or loss category.
 */
export type ExternalFixtureDiagnosticExpectation = {
  readonly code: ImportDiagnosticCode;
  readonly category?: ImportDiagnostic["category"] | undefined;
  readonly disposition?: ImportDiagnostic["disposition"] | undefined;
  readonly part?: string | undefined;
  readonly xpath?: string | undefined;
  readonly localName?: string | undefined;
  readonly mechanismHint?: string | undefined;
  readonly objectId?: number | undefined;
  readonly objectName?: string | undefined;
  readonly lossLost?: string | undefined;
  readonly lossRetainedAs?: string | undefined;
  readonly exactCount?: number | undefined;
  readonly minCount?: number | undefined;
};

export type ExternalFixtureDiagnostics = {
  /** Exact number of diagnostics expected from importing the raw fixture. */
  readonly total: number;
  /** Every observed diagnostic code must appear here. */
  readonly allowedCodes: readonly ImportDiagnosticCode[];
  /** Fixture-specific diagnostics that must appear with the declared shape. */
  readonly notable: readonly ExternalFixtureDiagnosticExpectation[];
};

export type ExternalFixtureImportedContext = {
  readonly document: CommonNode;
  readonly report: ImportReport;
};

export type ExternalFixtureRebuiltContext = {
  readonly document: CommonNode;
  readonly resolution: Resolution;
  readonly report: BuildReport;
  readonly pptx: Uint8Array;
  readonly validation: ValidationResult;
};

export type ExternalFixtureGeneratedSourceContext = {
  readonly document: CommonNode;
  readonly target: CodegenTarget;
  readonly result: CodegenResult;
};

type ExternalFixtureScenarioBase = {
  readonly id: string;
  readonly description: string;
  /** Path relative to `externalFixtureRoot`. */
  readonly file: string;
};

export type ImportableExternalFixtureScenario = ExternalFixtureScenarioBase & {
  readonly kind?: "importable" | undefined;
  readonly diagnostics: ExternalFixtureDiagnostics;
  /** Fixture-specific assertions over the editable imported document. */
  readonly assertImported?:
    | ((context: ExternalFixtureImportedContext) => void | Promise<void>)
    | undefined;
  /** Fixture-specific assertions over `validatePptx` of the raw input file. */
  readonly assertSourceValidation?:
    | ((validation: ValidationResult) => void | Promise<void>)
    | undefined;
  /** Fixture-specific variants that mutate a fresh copy of the raw input before importing it. */
  readonly assertSourceVariants?:
    | ((context: {
        readonly bytes: Uint8Array;
        readonly importBytes: (bytes: Uint8Array) => Promise<ImportResult>;
      }) => void | Promise<void>)
    | undefined;
  /** Fixture-specific code-generation expectations for the imported document. */
  readonly assertGeneratedSource?:
    | ((context: ExternalFixtureGeneratedSourceContext) => void)
    | undefined;
  /** Fixture-specific assertions over the rebuilt and validated PPTX. */
  readonly assertRebuilt?:
    | ((context: ExternalFixtureRebuiltContext) => void | Promise<void>)
    | undefined;
};

export type FatalExternalFixtureScenario = ExternalFixtureScenarioBase & {
  readonly kind: "fatal-import";
  readonly expectedIssue: {
    readonly code: FatalImportIssue["code"];
    readonly category: FatalImportIssue["category"];
    readonly disposition: FatalImportIssue["disposition"];
    readonly baseline?: string | undefined;
    readonly part?: string | undefined;
    readonly detectedNamespacePrefix?: string | undefined;
  };
};

export type ExternalFixtureScenario =
  | ImportableExternalFixtureScenario
  | FatalExternalFixtureScenario;

export type ExternalFixtureRunResult = {
  readonly scenarioId: string;
  readonly file: string;
  readonly kind: "importable" | "fatal-import";
  readonly imported?: ExternalFixtureImportedContext;
  readonly rebuilt?: ExternalFixtureRebuiltContext;
  readonly roundtrip?: RoundtripRunOutput;
};

function matchesDiagnosticExpectation(
  diagnostic: ImportDiagnostic,
  expected: ExternalFixtureDiagnosticExpectation,
): boolean {
  if (diagnostic.code !== expected.code) return false;
  if (
    expected.category !== undefined &&
    diagnostic.category !== expected.category
  )
    return false;
  if (
    expected.disposition !== undefined &&
    diagnostic.disposition !== expected.disposition
  )
    return false;
  if (expected.part !== undefined && diagnostic.location.part !== expected.part)
    return false;
  if (
    expected.xpath !== undefined &&
    diagnostic.location.xpath !== expected.xpath
  )
    return false;
  if (expected.objectId !== undefined) {
    if (!("objectId" in diagnostic.location)) return false;
    if (diagnostic.location.objectId !== expected.objectId) return false;
  }
  if (expected.objectName !== undefined) {
    if (!("objectName" in diagnostic.location)) return false;
    if (diagnostic.location.objectName !== expected.objectName) return false;
  }
  if (expected.localName !== undefined) {
    if (!("localName" in diagnostic)) return false;
    if (diagnostic.localName !== expected.localName) return false;
  }
  if (expected.mechanismHint !== undefined) {
    if (!("mechanismHint" in diagnostic)) return false;
    if (diagnostic.mechanismHint !== expected.mechanismHint) return false;
  }
  if (
    expected.lossLost !== undefined ||
    expected.lossRetainedAs !== undefined
  ) {
    if (!("loss" in diagnostic) || diagnostic.loss === undefined) return false;
    const loss = diagnostic.loss as {
      readonly lost?: string;
      readonly retainedAs?: string;
    };
    if (expected.lossLost !== undefined && loss.lost !== expected.lossLost)
      return false;
    if (
      expected.lossRetainedAs !== undefined &&
      loss.retainedAs !== expected.lossRetainedAs
    )
      return false;
  }
  return true;
}

function assertExternalFixtureDiagnostics(
  scenarioId: string,
  diagnostics: readonly ImportDiagnostic[],
  expected: ExternalFixtureDiagnostics,
): void {
  assert.equal(
    diagnostics.length,
    expected.total,
    `${scenarioId} import diagnostic count mismatch: ${JSON.stringify(
      diagnostics.map((diagnostic) => ({
        code: diagnostic.code,
        part: diagnostic.location.part,
        xpath: diagnostic.location.xpath,
      })),
    )}`,
  );

  for (const diagnostic of diagnostics) {
    assert.ok(
      expected.allowedCodes.includes(diagnostic.code),
      `${scenarioId} undeclared import diagnostic ${diagnostic.code} at ${diagnostic.location.part}${diagnostic.location.xpath ?? ""}`,
    );
  }

  for (const expectation of expected.notable) {
    const matches = diagnostics.filter((diagnostic) =>
      matchesDiagnosticExpectation(diagnostic, expectation),
    );
    if (expectation.exactCount !== undefined) {
      assert.equal(
        matches.length,
        expectation.exactCount,
        `${scenarioId} expected exactly ${expectation.exactCount} import diagnostics matching ${JSON.stringify(expectation)}, got ${matches.length}`,
      );
    } else {
      assert.ok(
        matches.length >= (expectation.minCount ?? 1),
        `${scenarioId} expected at least ${expectation.minCount ?? 1} import diagnostics matching ${JSON.stringify(expectation)}, got ${matches.length}`,
      );
    }
  }
}

/**
 * Runs one external fixture scenario: import, dual-target code generation, rebuild, zero-error
 * validation, and a pure-file roundtrip. Fatal baseline fixtures stop after asserting the import
 * rejection because no editable document exists to rebuild.
 */
export async function runExternalFixtureScenario(
  scenario: ExternalFixtureScenario,
): Promise<ExternalFixtureRunResult> {
  const sourceBytes = new Uint8Array(
    await readFile(join(externalFixtureRoot, scenario.file)),
  );

  if (scenario.kind === "fatal-import") {
    const importCopy = new Uint8Array(sourceBytes);
    let caught: unknown;
    try {
      await importDocument(importCopy);
    } catch (error) {
      caught = error;
    } finally {
      importCopy.fill(0);
    }
    assert.ok(
      caught instanceof ImportError,
      `${scenario.id} expected a fatal ImportError, got ${String(caught)}`,
    );
    const issue = caught.issue;
    assert.equal(issue.code, scenario.expectedIssue.code, scenario.id);
    assert.equal(issue.category, scenario.expectedIssue.category, scenario.id);
    assert.equal(
      issue.disposition,
      scenario.expectedIssue.disposition,
      scenario.id,
    );
    if (scenario.expectedIssue.part !== undefined) {
      assert.ok(
        "location" in issue && issue.location !== undefined,
        `${scenario.id} expected the fatal issue to carry a location`,
      );
      assert.equal(
        issue.location.part,
        scenario.expectedIssue.part,
        scenario.id,
      );
    }
    if (scenario.expectedIssue.baseline !== undefined) {
      assert.ok(
        issue.code === "unsupported-format-baseline",
        `${scenario.id} baseline expectation requires unsupported-format-baseline`,
      );
      assert.equal(
        issue.baseline,
        scenario.expectedIssue.baseline,
        scenario.id,
      );
    }
    if (scenario.expectedIssue.detectedNamespacePrefix !== undefined) {
      assert.ok(
        issue.code === "unsupported-format-baseline",
        `${scenario.id} namespace expectation requires unsupported-format-baseline`,
      );
      assert.ok(
        issue.detectedNamespace.startsWith(
          scenario.expectedIssue.detectedNamespacePrefix,
        ),
        `${scenario.id} strict namespace ${issue.detectedNamespace} does not start with ${scenario.expectedIssue.detectedNamespacePrefix}`,
      );
    }
    return {
      scenarioId: scenario.id,
      file: scenario.file,
      kind: "fatal-import",
    };
  }

  const importCopy = new Uint8Array(sourceBytes);
  const pendingImport = importDocument(importCopy);
  // Evidence that the editable document detaches from the caller buffer immediately.
  importCopy.fill(0);
  const imported = await pendingImport;

  assertExternalFixtureDiagnostics(
    scenario.id,
    imported.report.diagnostics,
    scenario.diagnostics,
  );
  await scenario.assertImported?.({
    document: imported.document,
    report: imported.report,
  });

  if (scenario.assertSourceValidation !== undefined) {
    await scenario.assertSourceValidation(
      await validatePptx(new Uint8Array(sourceBytes)),
    );
  }

  if (scenario.assertSourceVariants !== undefined) {
    await scenario.assertSourceVariants({
      bytes: new Uint8Array(sourceBytes),
      importBytes: (bytes) => importDocument(bytes),
    });
  }

  for (const target of ["vanilla", "react"] as const) {
    const result = generateDocumentSource(imported.document, { target });
    const source = result.files[result.entry];
    assert.equal(
      typeof source,
      "string",
      `${scenario.id} (${target}) missing string entry ${result.entry}`,
    );
    assert.ok(
      (source as string).trim().length > 0,
      `${scenario.id} (${target}) generated empty source`,
    );
    scenario.assertGeneratedSource?.({
      document: imported.document,
      target,
      result,
    });
  }

  const resolution = await resolveDocument(imported.document);
  const { pptx, report } = await emit(resolution);
  const validation = await validatePptx(pptx);
  assert.deepEqual(
    validation.errors,
    [],
    `${scenario.id} rebuilt PPTX validation failed`,
  );
  assert.equal(
    validation.presentation.application,
    expectedApplication,
    `${scenario.id} rebuilt PPTX must declare the pptxdk application identifier`,
  );
  const rebuilt: ExternalFixtureRebuiltContext = {
    document: imported.document,
    resolution,
    report,
    pptx,
    validation,
  };
  await scenario.assertRebuilt?.(rebuilt);

  const roundtrip = await runScenarioRoundtrip(pptx, { pages: [] });
  assert.deepEqual(
    roundtrip.importReport.diagnostics,
    [],
    `${scenario.id} roundtrip import must have zero unexpected diagnostics`,
  );
  assertNativeRoundtripEquivalence(
    scenario.id,
    validation,
    roundtrip.validation,
  );

  return {
    scenarioId: scenario.id,
    file: scenario.file,
    kind: "importable",
    imported: { document: imported.document, report: imported.report },
    rebuilt,
    roundtrip,
  };
}

/**
 * Runs every external fixture scenario and typechecks all generated dual-target sources in the
 * shared batch before returning. Fatal baseline fixtures contribute import rejection evidence only.
 */
export async function runExternalFixtureScenarios(
  scenarios: readonly ExternalFixtureScenario[],
): Promise<{
  readonly results: readonly ExternalFixtureRunResult[];
  readonly importableFixtureCount: number;
  readonly typecheckedCaseCount: number;
}> {
  const results: ExternalFixtureRunResult[] = [];
  const batchCases: BatchCodegenCase[] = [];

  for (const scenario of scenarios) {
    const result = await runExternalFixtureScenario(scenario);
    results.push(result);
    if (result.kind === "importable") {
      for (const target of ["vanilla", "react"] as const) {
        batchCases.push({
          scenarioId: scenario.id,
          originLabel: "roundtrip-imported",
          result: generateDocumentSource(result.imported!.document, { target }),
        });
      }
    }
  }

  const batch =
    batchCases.length === 0
      ? { typecheckedCaseCount: 0, relocatedRebuildCount: 0 }
      : await verifyBatchGeneratedSourcesAndRelocatedRebuilds(batchCases, []);
  assert.equal(
    batch.typecheckedCaseCount,
    batchCases.length,
    "External fixture batch must typecheck every generated source case",
  );

  return {
    results,
    importableFixtureCount: results.filter(
      (result) => result.kind === "importable",
    ).length,
    typecheckedCaseCount: batch.typecheckedCaseCount,
  };
}
