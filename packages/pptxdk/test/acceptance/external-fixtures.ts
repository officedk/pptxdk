import assert from "node:assert/strict";

import {
  CommonNode,
  DeckContainer,
  SlideContainer,
  defaultColorMap,
  isTheme,
  type PlaceholderMap,
  type Theme,
} from "@officedk/pptxdk";
import type { ChartProps } from "@officedk/pptxdk/react";
import type { ValidationResult } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

import type {
  ExternalFixtureScenario,
  ImportableExternalFixtureScenario,
} from "./acceptance-runner.ts";

type ProjectedSeries = {
  readonly name?: string | undefined;
  readonly categories?: readonly (string | null)[] | undefined;
  readonly values?: readonly (number | null)[] | undefined;
  readonly x?: readonly (number | null)[] | undefined;
  readonly y?: readonly (number | null)[] | undefined;
};

type ProjectedGroup = {
  readonly kind: string;
  readonly stacking?: string | undefined;
  readonly data?: {
    readonly kind?: string | undefined;
    readonly categories?: readonly string[] | undefined;
  };
  readonly series: readonly ProjectedSeries[];
};

function slidesOf(document: CommonNode): readonly SlideContainer[] {
  const slides: SlideContainer[] = [];
  const visit = (node: CommonNode): void => {
    for (const child of node.children) {
      if (!(child instanceof CommonNode)) continue;
      if (child instanceof SlideContainer && child.kind === "slide") {
        slides.push(child);
      } else if (child.type === "section") {
        visit(child);
      }
    }
  };
  visit(document);
  return slides;
}

function masterList(document: CommonNode): DeckContainer["masters"] {
  assert.ok(
    document instanceof DeckContainer,
    "Expected the imported fixture to produce a deck document",
  );
  return document.masters;
}

function chartPropsAt(
  document: CommonNode,
  slideIndex: number,
  objectIndex = 0,
): ChartProps {
  const slide = slidesOf(document)[slideIndex];
  assert.ok(slide, `Expected slide ${slideIndex + 1}`);
  const node = slide.children.filter(
    (child): child is CommonNode =>
      child instanceof CommonNode && child.kind === "chart",
  )[objectIndex];
  assert.ok(
    node,
    `Expected chart ${objectIndex + 1} on slide ${slideIndex + 1}`,
  );
  return node.props as unknown as ChartProps;
}

function groupsOf(props: ChartProps): readonly ProjectedGroup[] {
  return props.groups as unknown as readonly ProjectedGroup[];
}

function firstGroup(document: CommonNode, slideIndex: number): ProjectedGroup {
  const group = groupsOf(chartPropsAt(document, slideIndex))[0];
  assert.ok(group, `Expected a chart group on slide ${slideIndex + 1}`);
  return group;
}

function assertEmptyChartSeries(document: CommonNode): void {
  const emptyColumn = firstGroup(document, 0);
  assert.equal(emptyColumn.kind, "column");
  assert.equal(emptyColumn.data?.kind, "shared-categories");
  assert.deepEqual(emptyColumn.data?.categories, []);
  assert.deepEqual(emptyColumn.series[0]?.values, []);

  const missingColumn = firstGroup(document, 1);
  assert.deepEqual(missingColumn.data?.categories, ["Q1", "Q2", "Q3"]);
  assert.deepEqual(missingColumn.series[0]?.values, [null, null, null]);

  const zeroColumn = firstGroup(document, 2);
  assert.deepEqual(zeroColumn.data?.categories, ["Q1", "Q2", "Q3"]);
  assert.deepEqual(zeroColumn.series[0]?.values, [0, 0, 0]);

  const multiColumn = groupsOf(chartPropsAt(document, 3));
  assert.equal(multiColumn.length, 2);
  assert.equal(multiColumn[0]?.series.length, 2);
  assert.equal(multiColumn[1]?.series.length, 1);

  const pie = firstGroup(document, 4);
  assert.equal(pie.kind, "pie");
  assert.deepEqual(pie.data?.categories, []);
  assert.deepEqual(pie.series[0]?.values, []);

  assert.equal(firstGroup(document, 5).kind, "doughnut");

  const emptyScatter = firstGroup(document, 6);
  assert.equal(emptyScatter.kind, "scatter");
  assert.deepEqual(emptyScatter.series[0]?.x, []);
  assert.deepEqual(emptyScatter.series[0]?.y, []);

  const missingScatter = firstGroup(document, 7);
  assert.deepEqual(missingScatter.series[0]?.x, [null, null, null]);
  assert.deepEqual(missingScatter.series[0]?.y, [null, null, null]);

  const zeroScatter = firstGroup(document, 8);
  assert.deepEqual(zeroScatter.series[0]?.x, [0, 0, 0]);
  assert.deepEqual(zeroScatter.series[0]?.y, [0, 0, 0]);

  const line = groupsOf(chartPropsAt(document, 9));
  assert.equal(line.length, 1);
  assert.equal(line[0]?.kind, "line");
  assert.equal(line[0]?.series.length, 2);
}

function assertReboundColumnSeries(document: CommonNode): void {
  const column = firstGroup(document, 0);
  assert.equal(column.kind, "column");
  assert.deepEqual(column.data?.categories, ["A", "B"]);
  assert.deepEqual(column.series[0]?.values, [3, 7]);
}

function assertNoChartCacheErrors(
  validation: ValidationResult,
  partNumbers: readonly number[],
): void {
  for (const number of partNumbers) {
    const part = `ppt/charts/chart${number}.xml`;
    assert.deepEqual(
      validation.errors.filter(
        ({ code, part: errorPart }) =>
          errorPart === part && code === "invalid-chart-cache",
      ),
      [],
      `${part} must not report invalid-chart-cache`,
    );
  }
}

function assertWorkbookMismatch(
  validation: ValidationResult,
  partNumbers: readonly number[],
): void {
  for (const number of partNumbers) {
    const part = `ppt/charts/chart${number}.xml`;
    assert.ok(
      validation.errors.some(
        ({ code, part: errorPart }) =>
          errorPart === part && code === "chart-workbook-mismatch",
      ),
      `${part} must report chart-workbook-mismatch`,
    );
  }
}

const nativeChartUnsupportedReferences = [
  ["chart4", "barChart[1]/c:ser[1]"],
  ["chart4", "barChart[1]/c:ser[2]"],
  ["chart4", "barChart[2]/c:ser"],
  ["chart6", "doughnutChart/c:ser"],
  ["chart10", "lineChart/c:ser[1]"],
  ["chart10", "lineChart/c:ser[2]"],
] as const;

function multiLevelReferenceExpectations(): ImportableExternalFixtureScenario["diagnostics"]["notable"] {
  return nativeChartUnsupportedReferences.map(([part, path]) => ({
    code: "unsupported-mechanism" as const,
    category: "unsupported" as const,
    disposition: "omitted" as const,
    part: `ppt/charts/${part}.xml`,
    xpath: `/c:chartSpace/c:chart/c:plotArea/c:${path}/c:cat/c:multiLvlStrRef`,
    localName: "multiLvlStrRef",
    exactCount: 1,
  }));
}

const sharedCategoryDiagnostics = {
  total: 8,
  allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
  notable: [
    ...multiLevelReferenceExpectations(),
    { code: "unconsumed-xml", minCount: 2 },
  ],
} as const satisfies ImportableExternalFixtureScenario["diagnostics"];

const untouchedChartDiagnostics = {
  total: 7,
  allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
  notable: [
    ...multiLevelReferenceExpectations(),
    { code: "unconsumed-xml", minCount: 1 },
  ],
} as const satisfies ImportableExternalFixtureScenario["diagnostics"];

const wpsChartDiagnostics = {
  total: 2,
  allowedCodes: ["unconsumed-xml"],
  notable: [{ code: "unconsumed-xml", minCount: 2 }],
} as const satisfies ImportableExternalFixtureScenario["diagnostics"];

function assertCompatibilityFallback(
  report: import("@officedk/pptxdk").ImportReport,
  fixtureId: string,
  options: {
    readonly slideIndex: number;
    readonly objectName: string;
    readonly objectId: number;
    readonly lossLost: string;
    readonly retainedAs: string;
  },
): void {
  assert.ok(
    report.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "compatibility-fallback" &&
        diagnostic.location.slideIndex === options.slideIndex &&
        diagnostic.location.objectName === options.objectName &&
        diagnostic.location.objectId === options.objectId &&
        diagnostic.loss.lost === options.lossLost &&
        diagnostic.loss.retainedAs === options.retainedAs,
    ),
    `${fixtureId} must report compatibility fallback ${JSON.stringify(options)}`,
  );
}

function assertPlaceholderKinds(
  validation: ValidationResult,
  expected: readonly {
    readonly kind: string;
    readonly type?: string;
    readonly idx?: number;
  }[],
): void {
  for (const [index, entry] of expected.entries()) {
    const object = validation.slides[index]?.objects[0];
    assert.equal(object?.kind, entry.kind, `slide ${index + 1} kind`);
    if (entry.type !== undefined) {
      assert.equal(
        object?.placeholder?.type,
        entry.type,
        `slide ${index + 1} ph type`,
      );
    }
    if (entry.idx !== undefined) {
      assert.equal(
        object?.placeholder?.idx,
        entry.idx,
        `slide ${index + 1} ph idx`,
      );
    }
  }
}

export const externalFixtureScenarios: readonly ExternalFixtureScenario[] = [
  {
    id: "fixture-chart-pp-untouched",
    description:
      "PowerPoint 16 untouched empty chart series preserve [] categories/values, missing values as null, and zero values as 0.",
    file: "native-23-absent/23-absent-pp-untouched.pptx",
    diagnostics: untouchedChartDiagnostics,
    assertImported({ document }) {
      assertEmptyChartSeries(document);
    },
    assertSourceValidation(validation) {
      assertNoChartCacheErrors(validation, [1, 5, 7]);
    },
  },
  {
    id: "fixture-chart-wps-untouched",
    description:
      "WPS untouched empty chart series preserve [] categories/values, missing values as null, and zero values as 0.",
    file: "native-23-absent/23-absent-wps-untouched.pptx",
    diagnostics: wpsChartDiagnostics,
    assertImported({ document }) {
      assertEmptyChartSeries(document);
    },
    assertSourceValidation(validation) {
      assertNoChartCacheErrors(validation, [1, 5, 7]);
    },
  },
  {
    id: "fixture-chart-pp-filled-cells",
    description:
      "PowerPoint workbook cells filled without rebinding series ranges remain cache-less and surface chart-workbook-mismatch.",
    file: "native-23-absent/23-absent-pp-filled-cells.pptx",
    diagnostics: sharedCategoryDiagnostics,
    assertImported({ document }) {
      assertEmptyChartSeries(document);
    },
    assertSourceValidation(validation) {
      assertWorkbookMismatch(validation, [1, 5, 7]);
    },
  },
  {
    id: "fixture-chart-wps-filled-cells",
    description:
      "WPS workbook cells filled without rebinding series ranges remain cache-less and surface chart-workbook-mismatch.",
    file: "native-23-absent/23-absent-wps-filled-cells.pptx",
    diagnostics: wpsChartDiagnostics,
    assertImported({ document }) {
      assertEmptyChartSeries(document);
    },
    assertSourceValidation(validation) {
      assertWorkbookMismatch(validation, [1, 5, 7]);
    },
  },
  {
    id: "fixture-chart-pp-filled-range",
    description:
      "PowerPoint rebound ranges read the actual categories, values, pie slices, and scatter XY observations.",
    file: "native-23-absent/23-absent-pp-filled-range.pptx",
    diagnostics: sharedCategoryDiagnostics,
    assertImported({ document }) {
      assertReboundColumnSeries(document);
      const pie = firstGroup(document, 4);
      assert.equal(pie.kind, "pie");
      assert.deepEqual(pie.data?.categories, ["One", "Two"]);
      assert.deepEqual(pie.series[0]?.values, [2, 5]);
      const scatter = firstGroup(document, 6);
      assert.equal(scatter.kind, "scatter");
      assert.deepEqual(scatter.series[0]?.x, [2, 5]);
      assert.deepEqual(scatter.series[0]?.y, [4, 1]);
    },
  },
  {
    id: "fixture-chart-wps-series-ui",
    description:
      "WPS chart series UI rebound range reads the saved A/B categories and 3/7 values.",
    file: "native-23-absent/23-absent-wps-series-ui.pptx",
    diagnostics: wpsChartDiagnostics,
    assertImported({ document }) {
      assertReboundColumnSeries(document);
    },
  },
  {
    id: "fixture-masters-prs-slide-masters",
    description:
      "Zero-slide deck retains two masters, their preserve flags, backgrounds, and idle layouts.",
    file: "prs-slide-masters.pptx",
    diagnostics: {
      total: 12,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        { code: "unsupported-mechanism", minCount: 6 },
        { code: "unconsumed-xml", minCount: 6 },
      ],
    },
    assertImported({ document }) {
      const masters = masterList(document);
      assert.equal(masters.length, 2);
      assert.equal(masters[0]?.id, "master-1");
      assert.equal(masters[1]?.id, "master-2");
      assert.equal(masters[0]?.props["preserve"], undefined);
      assert.equal(masters[1]?.props["preserve"], true);
      assert.equal(masters[0]?.layouts[0]?.props["name"], "Blank");
      assert.equal(masters[1]?.layouts[0]?.props["name"], "Blank");
      assert.deepEqual(
        { ...(masters[0]?.props["background"] as Record<string, unknown>) },
        { ref: 1001, color: "bg1" },
      );
      assert.deepEqual(
        { ...(masters[1]?.props["background"] as Record<string, unknown>) },
        { ref: 1001, color: "bg1" },
      );
    },
    assertRebuilt({ validation }) {
      assert.equal(validation.presentation.slideCount, 0);
      assert.equal(validation.masters?.length, 2);
      assert.equal(validation.masters?.[0]?.preserve, undefined);
      assert.equal(validation.masters?.[1]?.preserve, true);
      assert.equal(validation.masters?.[0]?.layouts[0]?.preserve, true);
      assert.equal(validation.masters?.[1]?.layouts[0]?.preserve, true);
    },
  },
  {
    id: "fixture-masters-with-master",
    description:
      "Shared layout objects stay on the layout, master background and footer placeholders survive rebuild without flattening into slides.",
    file: "WithMaster.pptx",
    diagnostics: {
      total: 11,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        { code: "unsupported-mechanism", minCount: 2 },
        { code: "unconsumed-xml", minCount: 9 },
      ],
    },
    assertImported({ document }) {
      const masters = masterList(document);
      assert.equal(slidesOf(document).length, 2);
      assert.deepEqual(
        { ...(masters[0]?.props["background"] as Record<string, unknown>) },
        { ref: 1001, color: "bg1" },
      );
      assert.equal(masters[0]?.layouts[0]?.children.length, 1);
      const sharedText = masters[0]?.layouts[0]?.children[0] as CommonNode;
      assert.equal(sharedText.props["name"], "TextBox 6");
    },
    assertRebuilt({ validation }) {
      assert.equal(validation.masters?.[0]?.layouts[0]?.objects?.length, 1);
      assert.equal(
        validation.masters?.[0]?.layouts[0]?.objects?.[0]?.name,
        "TextBox 6",
      );
      for (const slide of validation.slides) {
        assert.equal(
          slide.objects.some((object) => object.name === "TextBox 6"),
          false,
          "Shared layout TextBox 6 must not be flattened into slides",
        );
      }
      assert.deepEqual(
        validation.slides[1]?.footerPlaceholders?.map(
          (placeholder) => placeholder.kind,
        ),
        ["ftr"],
      );
      assert.equal(
        validation.slides[1]?.footerPlaceholders?.[0]?.text,
        "Footer from the master slide",
      );
    },
  },
  {
    id: "fixture-masters-brand-inheritance",
    description:
      "Brand master preserves shared badge, two layouts, and differentiates inherited title size from an equal explicit override.",
    file: "brand-master-inheritance-override.pptx",
    diagnostics: {
      total: 80,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        { code: "unsupported-mechanism", minCount: 1 },
        { code: "unconsumed-xml", minCount: 79 },
      ],
    },
    assertImported({ document }) {
      const masters = masterList(document);
      assert.equal(slidesOf(document).length, 2);
      assert.equal(masters.length, 1);
      assert.equal(masters[0]?.layouts.length, 2);
      const names = masters[0]?.children
        .filter((child): child is CommonNode => child instanceof CommonNode)
        .map((child) => child.props["name"]);
      assert.ok(names?.includes("BrandBadge"), "Expected shared BrandBadge");
    },
    assertGeneratedSource({ target, result }) {
      const source = result.files[result.entry];
      assert.equal(typeof source, "string");
      assert.match(
        source as string,
        /Locked Brand Title/u,
        `${target} explicit title`,
      );
      assert.match(
        source as string,
        /Inherited Brand Title/u,
        `${target} inherited title`,
      );
      assert.match(source as string, /BrandBadge/u, `${target} shared badge`);
      assert.match(
        source as string,
        /Brand Idle Content/u,
        `${target} idle layout`,
      );
      assert.match(source as string, /#F8FAFC/u, `${target} master background`);
    },
    assertRebuilt({ validation }) {
      assert.equal(validation.masters?.length, 1);
      assert.equal(validation.masters?.[0]?.layouts.length, 2);
      assert.equal(validation.masters?.[0]?.objects?.[0]?.name, "BrandBadge");
      for (const slide of validation.slides) {
        assert.equal(
          slide.objects.some((object) => object.name === "BrandBadge"),
          false,
          "Shared BrandBadge must not be flattened into slides",
        );
      }
      assert.equal(
        validation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs[0]
          ?.fontSizePt,
        undefined,
        "Inherited brand title must omit local fontSize",
      );
      assert.equal(
        validation.slides[1]?.objects[0]?.text?.paragraphs[0]?.runs[0]
          ?.fontSizePt,
        32,
        "Explicit brand title override must retain 32pt",
      );
    },
  },
  {
    id: "fixture-masters-layouts",
    description:
      "Idle layouts and layout-level inheritance survive, including the slide 7 fallback sentinel and footer placeholders.",
    file: "layouts.pptx",
    diagnostics: {
      total: 12,
      allowedCodes: [
        "unsupported-mechanism",
        "unconsumed-xml",
        "compatibility-fallback",
      ],
      notable: [
        { code: "unsupported-mechanism", minCount: 2 },
        { code: "unconsumed-xml", minCount: 9 },
        {
          code: "compatibility-fallback",
          part: "ppt/slides/slide7.xml",
          lossLost: "master-layout-inheritance",
          lossRetainedAs: "text",
        },
      ],
    },
    assertImported({ document }) {
      const masters = masterList(document);
      const slides = slidesOf(document);
      assert.equal(slides.length, 10);
      assert.equal(masters[0]?.layouts.length, 11);
      const slide5 = slides[4]!;
      assert.ok(slide5.placeholder("body-1") !== undefined);
      assert.ok(slide5.placeholder("content-2") !== undefined);
      assert.ok(slide5.placeholder("body-3") !== undefined);
      assert.ok(slide5.placeholder("content-4") !== undefined);
      assert.equal(slides[0]?.props["footer"], undefined);
      assert.equal(slides[0]?.props["slideNumber"], undefined);
      assert.equal(
        (slides[9]?.props["dateTime"] as { readonly text?: string } | undefined)
          ?.text,
        "Friday, October 21, 2011",
      );
      assert.equal(
        (slides[9]?.props["footer"] as { readonly text?: string } | undefined)
          ?.text,
        "Apache Software Foundation",
      );
      assert.ok(slides[9]?.props["slideNumber"] !== undefined);
    },
    assertRebuilt({ resolution, validation }) {
      assert.equal(
        resolution.report.slides[6]?.objects[0]?.text,
        "Blank with Default Title",
      );
      assert.equal(validation.masters?.[0]?.layouts.length, 11);
      for (const layout of validation.masters?.[0]?.layouts ?? []) {
        assert.equal(layout.preserve, true);
      }
      assert.equal(validation.slides.length, 10);
      assert.equal(validation.slides[4]?.objects[1]?.hasLocalTransform, false);
      const sentinel = validation.slides[6]?.objects[0];
      assert.equal(sentinel?.placeholder, undefined);
      assert.deepEqual(sentinel?.boxEmu, {
        x: 457200,
        y: 274638,
        width: 8229600,
        height: 1143000,
      });
      assert.deepEqual(
        validation.slides[9]?.footerPlaceholders?.map(
          (placeholder) => placeholder.kind,
        ),
        ["dt", "ftr", "sldNum"],
      );
      assert.equal(
        validation.slides[9]?.footerPlaceholders?.[2]?.hasSlideNumberField,
        true,
      );
    },
  },
  {
    id: "fixture-masters-placeholder-layout-color",
    description:
      "Layout color and size inheritance survives while the slide omits local color and size, and custom color maps are preserved.",
    file: "placeholder-layout-color.pptx",
    diagnostics: {
      total: 168,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        {
          code: "unsupported-mechanism",
          part: "ppt/notesMasters/notesMaster1.xml",
          mechanismHint: "notesMaster-custom-color-map",
          lossLost: "custom-print-layout",
          lossRetainedAs: "default-notes-master",
        },
        { code: "unconsumed-xml", minCount: 8 },
      ],
    },
    assertImported({ document }) {
      const master = masterList(document)[0]!;
      assert.equal((master.theme as Theme).colors.dk1, "#2D2842");
      assert.deepEqual(
        { ...(master.props["colorMap"] as Record<string, string>) },
        { ...defaultColorMap, bg2: "dk2", tx2: "lt2" },
      );
    },
    assertRebuilt({ validation, pptx }) {
      assert.equal(validation.slides[0]?.objects[0]?.hasLocalTransform, true);
      assert.equal(validation.slides[0]?.objects[0]?.text?.text, "CYAN TEXT");
      const entries = unzipSync(pptx);
      assert.match(
        strFromU8(entries["ppt/slideLayouts/slideLayout1.xml"]!),
        /sz="3500".*00FFFF/u,
      );
      assert.doesNotMatch(
        strFromU8(entries["ppt/slides/slide1.xml"]!),
        /00FFFF|sz="3500"/u,
      );
    },
  },
  {
    id: "fixture-masters-layout-header-recovery",
    description:
      "Slide layout declaring the PowerPoint-rejected header placeholder type recovers to a generic object and rebuilds cleanly.",
    file: "layout-header-placeholder-recovery.pptx",
    diagnostics: {
      total: 1,
      allowedCodes: ["invalid-xml-value"],
      notable: [
        {
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          part: "ppt/slideLayouts/slideLayout1.xml",
          xpath: "/p:sldLayout/p:cSld/p:spTree/p:sp/p:nvSpPr/p:nvPr/p:ph",
          exactCount: 1,
        },
      ],
    },
    assertImported({ document, report }) {
      const diagnostic = report.diagnostics[0];
      assert.ok(
        diagnostic !== undefined,
        "Expected one layout recovery diagnostic",
      );
      assert.ok(diagnostic.code === "invalid-xml-value");
      assert.equal(diagnostic.attributeOrElement, "p:ph/@type");
      assert.equal(diagnostic.rawValue, "hdr");
      const layout = masterList(document)[0]?.layouts[0];
      assert.ok(layout !== undefined, "Expected the imported slide layout");
      assert.deepEqual(
        Object.values(
          (layout.props["placeholders"] ?? {}) as PlaceholderMap,
        ).map((placeholder) => placeholder.type),
        ["obj"],
      );
    },
    assertRebuilt({ validation }) {
      assert.deepEqual(validation.errors, []);
      const layouts = validation.masters?.flatMap((master) => master.layouts);
      assert.equal(layouts?.length, 1);
      assert.deepEqual(
        layouts?.[0]?.placeholders?.map((placeholder) => placeholder.type),
        ["obj"],
      );
      for (const layout of layouts ?? []) {
        assert.equal(
          layout.placeholders?.some(
            (placeholder) => placeholder.type === "hdr",
          ),
          false,
          "Rebuilt slide layout must not declare hdr",
        );
      }
    },
  },
  {
    id: "fixture-import-smartart-fallback",
    description:
      "SmartArt graphicFrame falls back to a native group with a compatibility-fallback diagnostic.",
    file: "SmartArt.pptx",
    diagnostics: {
      total: 77,
      allowedCodes: ["unconsumed-xml", "compatibility-fallback"],
      notable: [
        {
          code: "compatibility-fallback",
          part: "ppt/slides/slide1.xml",
          objectName: "Diagram 3",
          objectId: 4,
          lossLost: "native-mechanism",
          lossRetainedAs: "group",
        },
      ],
    },
    assertImported({ document, report }) {
      assert.equal(slidesOf(document).length, 1);
      assertCompatibilityFallback(report, "SmartArt", {
        slideIndex: 0,
        objectName: "Diagram 3",
        objectId: 4,
        lossLost: "native-mechanism",
        retainedAs: "group",
      });
      const slide = slidesOf(document)[0]!;
      assert.ok(
        slide.children.some(
          (child) => child instanceof CommonNode && child.kind === "group",
        ),
        "SmartArt fallback must materialize a native group",
      );
    },
    assertGeneratedSource({ target, result }) {
      const source = result.files[result.entry] as string;
      assert.match(
        source,
        target === "vanilla" ? /\bgroup\(/u : /<Group[\s>]/u,
      );
    },
    assertRebuilt({ validation }) {
      assert.equal(validation.slides.length, 1);
      assert.ok(
        validation.slides[0]?.objects.some((object) => object.kind === "group"),
        "Rebuilt SmartArt fallback must remain a native group",
      );
    },
  },
  {
    id: "fixture-import-notes-master",
    description:
      "Standard notes master placeholders are accepted while the custom notes-master picture is reported and omitted.",
    file: "prs-notes.pptx",
    diagnostics: {
      total: 4,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        {
          code: "unsupported-mechanism",
          part: "ppt/notesMasters/notesMaster1.xml",
          localName: "pic",
          mechanismHint: "notesMaster-custom-object",
          objectName: "Picture 7",
          objectId: 8,
          lossLost: "custom-print-layout",
          lossRetainedAs: "default-notes-master",
        },
      ],
    },
    assertImported({ document, report }) {
      assert.equal(slidesOf(document).length, 1);
      assert.equal(
        report.diagnostics.filter((diagnostic) =>
          diagnostic.location.part.startsWith("ppt/notesMasters/"),
        ).length,
        1,
      );
    },
  },
  {
    id: "fixture-import-themes",
    description:
      "Seven distinct theme parts, inverted color maps, theme overrides, and format schemes survive import while 3D effects are reported.",
    file: "themes.pptx",
    diagnostics: {
      total: 379,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        {
          code: "unsupported-mechanism",
          part: "ppt/theme/theme1.xml",
          mechanismHint: "format-effect:scene3d",
        },
        { code: "unconsumed-xml", minCount: 1 },
      ],
    },
    assertImported({ document, report }) {
      const masters = masterList(document);
      assert.equal(slidesOf(document).length, 10);
      assert.equal(masters.length, 7);
      const themes = masters.map((master) => master.theme as Theme);
      for (const theme of themes) assert.equal(isTheme(theme), true);
      assert.equal(new Set(themes).size, 7);
      assert.equal(themes[0]?.colors.dk1, "#000000");
      assert.equal(themes[0]?.colors.lt1, "#FFFFFF");
      assert.equal(themes[2]?.name, "Austin");
      assert.equal(themes[2]?.colors.accent1, "#94C600");
      assert.equal(themes[4]?.name, "Trek");
      assert.equal(themes[4]?.colors.accent1, "#F0A22E");
      assert.equal(themes[6]?.name, "Tradeshow");
      assert.equal(themes[6]?.colors.dk1, "#3F3F3F");
      assert.ok((themes[0]?.formatScheme?.bgFillStyles?.length ?? 0) >= 3);
      assert.ok((themes[6]?.formatScheme?.bgFillStyles?.length ?? 0) >= 3);
      assert.deepEqual(
        { ...(masters[6]?.props["colorMap"] as Record<string, string>) },
        {
          ...defaultColorMap,
          bg1: "dk1",
          tx1: "lt1",
          bg2: "dk2",
          tx2: "lt2",
        },
      );
      assert.deepEqual(
        {
          ...(masters[0]?.layouts[5]?.props["colorMapOverride"] as Record<
            string,
            string
          >),
        },
        { ...defaultColorMap },
      );
      assert.deepEqual(
        {
          ...(masters[4]?.layouts[2]?.props["colorMapOverride"] as Record<
            string,
            string
          >),
        },
        {
          ...defaultColorMap,
          bg1: "dk1",
          tx1: "lt1",
          bg2: "dk2",
          tx2: "lt2",
        },
      );
      assert.deepEqual(
        report.diagnostics.filter(
          (diagnostic) =>
            diagnostic.code === "unconsumed-xml" &&
            (diagnostic.location.part.startsWith("ppt/theme/") ||
              diagnostic.location.xpath?.includes("clrMap") === true),
        ),
        [],
      );
    },
  },
  {
    id: "fixture-placeholders-populated",
    description:
      "Populated placeholder bindings for picture, clip art, table, chart, text, and SmartArt rebuild cleanly with SmartArt falling back to a group.",
    file: "ph-populated-placeholders.pptx",
    diagnostics: {
      total: 52,
      allowedCodes: [
        "unsupported-mechanism",
        "unconsumed-xml",
        "compatibility-fallback",
      ],
      notable: [
        {
          code: "compatibility-fallback",
          part: "ppt/slides/slide8.xml",
          objectName: "SmartArt Placeholder 2",
          objectId: 3,
          lossLost: "native-mechanism",
          lossRetainedAs: "group",
        },
        {
          code: "unsupported-mechanism",
          part: "ppt/slides/slide3.xml",
          localName: "tableStyleId",
        },
      ],
    },
    assertImported({ document, report }) {
      assert.equal(slidesOf(document).length, 9);
      assertCompatibilityFallback(report, "ph-populated", {
        slideIndex: 7,
        objectName: "SmartArt Placeholder 2",
        objectId: 3,
        lossLost: "native-mechanism",
        retainedAs: "group",
      });
    },
    assertRebuilt({ validation }) {
      assert.equal(validation.slides.length, 9);
      assertPlaceholderKinds(validation, [
        { kind: "image", type: "pic", idx: 10 },
        { kind: "image", type: "clipArt", idx: 10 },
        { kind: "table", type: "tbl", idx: 10 },
        { kind: "chart", type: "chart", idx: 10 },
        { kind: "shape", type: "title" },
        { kind: "shape", type: "obj", idx: 10 },
        { kind: "shape", type: "body" },
        { kind: "group" },
        { kind: "shape", type: "media", idx: 10 },
      ]);
      assert.equal(validation.slides[0]?.objects[0]?.hasLocalTransform, false);
      assert.equal(validation.slides[0]?.objects[0]?.crop?.top, 23715);
      assert.equal(validation.slides[1]?.objects[0]?.hasLocalTransform, false);
      assert.equal(validation.slides[8]?.objects[0]?.hasLocalTransform, false);
      assert.equal(validation.slides[8]?.objects[0]?.text, undefined);
    },
  },
  {
    id: "fixture-placeholders-unpopulated",
    description:
      "Unpopulated placeholder types preserve empty bindings without text bodies, and placeholder shape fills/effects report unsupported mechanisms.",
    file: "ph-unpopulated-placeholders.pptx",
    diagnostics: {
      total: 12,
      allowedCodes: ["unsupported-mechanism", "unconsumed-xml"],
      notable: [
        {
          code: "unsupported-mechanism",
          part: "ppt/theme/theme1.xml",
          mechanismHint: "format-effect:scene3d",
        },
      ],
    },
    assertImported({ document }) {
      const slides = slidesOf(document);
      assert.equal(slides.length, 9);
    },
    async assertSourceVariants({ bytes, importBytes }) {
      const entries = unzipSync(bytes);
      const slide4Xml = strFromU8(entries["ppt/slides/slide4.xml"]!);
      entries["ppt/slides/slide4.xml"] = strToU8(
        slide4Xml.replace(
          "<p:spPr/>",
          '<p:spPr><a:solidFill><a:srgbClr val="DC2626"/></a:solidFill><a:effectLst><a:outerShdw blurRad="50800"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></p:spPr>',
        ),
      );
      const supported = await importBytes(zipSync(entries));
      assert.deepEqual(
        supported.report.diagnostics.filter(
          (diagnostic) => diagnostic.location.part === "ppt/slides/slide4.xml",
        ),
        [],
      );
      const supportedSlides = slidesOf(supported.document);
      const placeholder = supportedSlides[3]?.children.find(
        (child): child is CommonNode =>
          child instanceof CommonNode && child.kind === "placeholder",
      );
      const placeholderStyle = placeholder?.props["style"] as
        | {
            readonly background?: string;
            readonly boxShadow?: { readonly color?: string };
          }
        | undefined;
      assert.equal(placeholderStyle?.background, "#DC2626");
      assert.equal(placeholderStyle?.boxShadow?.color, "#000000");
      const unsupportedEntries = unzipSync(bytes);
      unsupportedEntries["ppt/slides/slide4.xml"] = strToU8(
        slide4Xml.replace(
          "<p:spPr/>",
          '<p:spPr><a:pattFill prst="pct5"/><a:effectLst><a:glow rad="50800"/></a:effectLst></p:spPr>',
        ),
      );
      const unsupported = await importBytes(zipSync(unsupportedEntries));
      const localNames = unsupported.report.diagnostics
        .filter(
          (diagnostic) =>
            diagnostic.code === "unsupported-mechanism" &&
            diagnostic.location.part === "ppt/slides/slide4.xml",
        )
        .map((diagnostic) =>
          "localName" in diagnostic ? diagnostic.localName : undefined,
        );
      assert.ok(localNames.includes("pattFill"), "Expected pattFill loss");
      assert.ok(localNames.includes("glow"), "Expected glow loss");
    },
    assertRebuilt({ validation }) {
      assert.equal(validation.slides.length, 9);
      assertPlaceholderKinds(validation, [
        { kind: "shape", type: "title" },
        { kind: "shape", type: "obj" },
        { kind: "shape", type: "body" },
        { kind: "shape", type: "chart" },
        { kind: "shape", type: "tbl" },
        { kind: "shape", type: "dgm" },
        { kind: "shape", type: "media" },
        { kind: "shape", type: "clipArt" },
        { kind: "shape", type: "pic" },
      ]);
      for (const [index, slide] of validation.slides.entries()) {
        assert.equal(slide.objects[0]?.hasLocalTransform, false);
        if (index >= 3) assert.equal(slide.objects[0]?.text, undefined);
      }
    },
  },
  {
    id: "fixture-import-strict-baseline",
    description:
      "ISO/IEC 29500 Strict input aborts with a structured unsupported-format-baseline issue.",
    kind: "fatal-import",
    file: "strict-anchorModified.pptx",
    expectedIssue: {
      code: "unsupported-format-baseline",
      category: "unsupported",
      disposition: "aborted",
      baseline: "ISO/IEC 29500 Strict",
      part: "_rels/.rels",
      detectedNamespacePrefix: "http://purl.oclc.org/ooxml/",
    },
  },
];
