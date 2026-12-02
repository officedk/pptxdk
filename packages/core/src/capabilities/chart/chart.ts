import {
  fontPresentationContributions,
  type FontEmbeddingUse,
} from "#/capabilities/shared/font/font-embedding.ts";
import {
  parseLinkTarget,
  parseMorphKey,
  parseOptionalName,
} from "#/capabilities/shared/identity.ts";
import {
  motionAnnotations,
  pickMotionProps,
} from "#/capabilities/shared/motion-api.ts";
import { compatiblePlaceholderRoles } from "#/capabilities/shared/placeholder-roles.ts";
import { resolvePlaceholderGeometry } from "#/capabilities/shared/style-inheritance.ts";
import {
  writeChartTextProperties,
  writeChartTitle,
  type MissingGlyphIssue,
  type TextResourceClaim,
} from "#/capabilities/shared/text-service.ts";
import type { TextStyle } from "#/capabilities/shared/text-service.ts";
import { resolveGradientSpec } from "#/capabilities/shared/visual.ts";
import {
  isTextGradient,
  zodIssueField,
  CapabilityError,
  colorMapSchema,
  themeOverrideSchema,
  parseCapabilityLayoutContract,
  validateTextStyle,
  type BoundObjectCapability,
  type BoundObjectNativeCollaboration,
  type CapabilityFontUsageClaim,
  type CapabilityInput,
  type CapabilityLayoutMeasurement,
  type CapabilityLayoutRequest,
  type CapabilityParseContext,
  type ColorValue,
  type EmitContext,
  type EmitOutput,
  type Rect,
  type LayoutStyle,
  type NativePlaceholderRef,
  type ObjectCapabilityModule,
  type ObjectResolveContext,
  type ObjectResolution,
  type PaintContext,
  type PaintOutput,
  type SealedCanvasMechanism,
  type ThemeContext,
} from "#/kernel/capability.ts";
import { defineCanvasMechanism } from "#/kernel/pptx-read/index.ts";
import {
  effectiveThemeWithOverride,
  hasThemeOverrideContent,
  namespaces,
  themeOverrideContentType,
  themeOverridePartTemplate,
  themeOverrideXml,
} from "#/kernel/pptx-write/xml.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";
import { themeContextOverride } from "#/kernel/theme.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import { chartCodegen } from "./chart-codegen.ts";
import type { ChartFill } from "./chart-fill.ts";
import {
  chartImportHandler,
  chartPlaceholderImportHandler,
} from "./chart-import.ts";
import { mergeDataLabels } from "./chart-labels.ts";
import {
  textOnlyChartStyle,
  type ParsedChart,
  type ParsedChartGroup,
  type ParsedChartSeries,
  type ParsedBubbleSeries,
  type ParsedScatterSeries,
} from "./chart-model.ts";
import {
  chartAllowedPropKeys,
  chartStyleKeys,
  parseChartCoordinateBySchema,
  parseChartExtentBySchema,
  parseChartLegendBySchema,
  parseChartPlotAreaBySchema,
  parseChartTitleBySchema,
  parseChartXmlTextBySchema,
} from "./chart-schemas.ts";
import { resolveChartTopology } from "./chart-topology.ts";
import type {
  ChartAxis,
  ChartDataLabelSettings,
  ChartLine,
  ChartMarker,
  ChartTitle,
} from "./chart-types.ts";
import { chartFrameXml, chartPartXml } from "./chart-xml.ts";
import { dataTableRows } from "./data-table.ts";
import {
  chartUsesCategoryLabelRange,
  type ChartTextStyleXml,
  type PointLabelXml,
} from "./native-labels.ts";
import { drawChartPreview } from "./preview/index.ts";
import { collectLegendEntries } from "./preview/legend.ts";
import { buildCategoryAxisScale } from "./preview/scales.ts";
import {
  collectCategoryFitPoints,
  collectScatterFitPoints,
  fitTrendline,
  trendlineLabelLines,
} from "./preview/trendlines.ts";
import { chartWorkbook } from "./workbook.ts";

const chartRelationship =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const packageRelationship =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
const chartContentType =
  "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const workbookContentType =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
function fail(code: string, message: string, field?: string): never {
  throw new CapabilityError(code, message, undefined, { field });
}

type ResolvedChartModel = {
  readonly parsed: ParsedChart;
  readonly box: Rect;
  readonly name: string;
  readonly textStyles: ChartTextStyleXml;
  readonly theme: ThemeContext;
  readonly fontUses: readonly FontEmbeddingUse[];
  readonly missingGlyphErrors: readonly MissingGlyphIssue[];
  readonly placeholder?: NativePlaceholderRef;
};

function emitChartModel(
  model: ResolvedChartModel,
  emitContext: EmitContext,
): EmitOutput {
  const embedFonts = emitContext.options.embedFonts;
  if (
    (embedFonts === "full" || embedFonts === "subset") &&
    model.missingGlyphErrors.length > 0
  ) {
    const issue = model.missingGlyphErrors[0]!;
    throw new CapabilityError("font-missing-glyph", issue.message, undefined, {
      font: issue.font,
      characters: issue.characters,
    });
  }
  const workbook = chartWorkbook(model.parsed);
  const override = model.parsed.themeOverride;
  const themeOverridePart =
    override !== undefined && hasThemeOverrideContent(override)
      ? new TextEncoder().encode(
          themeOverrideXml(
            override,
            effectiveThemeWithOverride(
              model.theme.theme,
              themeContextOverride(model.theme),
            ),
          ),
        )
      : undefined;
  const relationshipId = emitContext.registerPackagePart({
    part: {
      pathTemplate: "ppt/charts/chart{n}.xml",
      contentType: chartContentType,
    },
    relationshipType: chartRelationship,
    content(relatedRelationshipIds) {
      const [workbookRelationshipId] = relatedRelationshipIds;
      if (workbookRelationshipId === undefined) {
        fail(
          "invalid-part",
          "Chart part requires embedded workbook relationship",
        );
      }
      return chartPartXml(
        model.parsed,
        model.box,
        workbookRelationshipId,
        model.textStyles,
        model.theme,
      );
    },
    relatedParts: [
      {
        pathTemplate: "ppt/embeddings/Microsoft_Excel_Worksheet{n}.xlsx",
        contentType: workbookContentType,
        relationshipType: packageRelationship,
        bytes: workbook,
      },
      ...(themeOverridePart === undefined
        ? []
        : [
            {
              pathTemplate: themeOverridePartTemplate,
              contentType: themeOverrideContentType,
              relationshipType: `${namespaces.r}/themeOverride`,
              bytes: themeOverridePart,
              independentSequence: true,
            },
          ]),
    ],
  });
  const presentationContributions = fontPresentationContributions(
    model.fontUses,
    embedFonts,
  );
  return {
    xml: chartFrameXml(
      emitContext.id,
      model.name,
      model.box,
      relationshipId,
      emitContext.nativeLink,
      model.placeholder,
    ),
    ...(presentationContributions.length === 0
      ? {}
      : { presentationContributions }),
  };
}

function paintChartModel(
  model: ResolvedChartModel,
  paintContext: PaintContext,
): PaintOutput {
  const paintBox = paintContext.box ?? model.box;
  return drawChartPreview(model.parsed, paintBox, {
    ...paintContext,
    theme: model.theme,
  });
}

function defineChartCanvasMechanism<const Key extends string>(key: Key) {
  return defineCanvasMechanism({
    key,
    role: "canvas",
    emit: emitChartModel,
    paint: paintChartModel,
    import: chartImportHandler,
  });
}

export const chartColumnMechanism = defineChartCanvasMechanism("chart-column");
export const chartBarMechanism = defineChartCanvasMechanism("chart-bar");
export const chartLineMechanism = defineChartCanvasMechanism("chart-line");
export const chartAreaMechanism = defineChartCanvasMechanism("chart-area");
export const chartPieOfPieMechanism =
  defineChartCanvasMechanism("chart-pie-of-pie");
export const chartBarOfPieMechanism =
  defineChartCanvasMechanism("chart-bar-of-pie");
export const chartPieMechanism = defineChartCanvasMechanism("chart-pie");
export const chartDoughnutMechanism =
  defineChartCanvasMechanism("chart-doughnut");
export const chartStockMechanism = defineChartCanvasMechanism("chart-stock");
export const chartRadarMechanism = defineChartCanvasMechanism("chart-radar");
export const chartBubbleMechanism = defineChartCanvasMechanism("chart-bubble");
export const chartScatterMechanism =
  defineChartCanvasMechanism("chart-scatter");
/** Typed native canvas mechanism connecting emit, paint, and import for `chart-placeholder`. */
export const chartPlaceholderMechanism = defineCanvasMechanism({
  key: "chart-placeholder",
  role: "canvas",
  emit: emitChartModel,
  paint: paintChartModel,
  import: chartPlaceholderImportHandler,
});

export const chartDataTableMechanism =
  defineChartCanvasMechanism("chart-data-table");
export const chartAnalysisLinesMechanism = defineChartCanvasMechanism(
  "chart-analysis-lines",
);
export const chartDateAxisMechanism =
  defineChartCanvasMechanism("chart-date-axis");
export const chartDataLabelsMechanism =
  defineChartCanvasMechanism("chart-data-labels");
export const chartTrendlineMechanism =
  defineChartCanvasMechanism("chart-trendline");
export const chartErrorBarsMechanism =
  defineChartCanvasMechanism("chart-error-bars");
export const chartMarkersAndPointsMechanism = defineChartCanvasMechanism(
  "chart-markers-and-points",
);

const chartMechanismsByKind = {
  column: chartColumnMechanism,
  bar: chartBarMechanism,
  line: chartLineMechanism,
  area: chartAreaMechanism,
  pieOfPie: chartPieOfPieMechanism,
  barOfPie: chartBarOfPieMechanism,
  pie: chartPieMechanism,
  doughnut: chartDoughnutMechanism,
  stock: chartStockMechanism,
  radar: chartRadarMechanism,
  bubble: chartBubbleMechanism,
  scatter: chartScatterMechanism,
} as const;

/** Chart module validates input and resolves chart data/configuration for native emit and static paint. */
export const chartCapability: ObjectCapabilityModule<
  BoundObjectCapability,
  readonly [
    SealedCanvasMechanism<"chart-column">,
    SealedCanvasMechanism<"chart-bar">,
    SealedCanvasMechanism<"chart-line">,
    SealedCanvasMechanism<"chart-area">,
    SealedCanvasMechanism<"chart-pie-of-pie">,
    SealedCanvasMechanism<"chart-bar-of-pie">,
    SealedCanvasMechanism<"chart-pie">,
    SealedCanvasMechanism<"chart-doughnut">,
    SealedCanvasMechanism<"chart-stock">,
    SealedCanvasMechanism<"chart-radar">,
    SealedCanvasMechanism<"chart-bubble">,
    SealedCanvasMechanism<"chart-scatter">,
    SealedCanvasMechanism<"chart-placeholder">,
    SealedCanvasMechanism<"chart-data-table">,
    SealedCanvasMechanism<"chart-analysis-lines">,
    SealedCanvasMechanism<"chart-date-axis">,
    SealedCanvasMechanism<"chart-data-labels">,
    SealedCanvasMechanism<"chart-trendline">,
    SealedCanvasMechanism<"chart-error-bars">,
    SealedCanvasMechanism<"chart-markers-and-points">,
  ]
> = {
  declaration: "chart",
  codegen: chartCodegen,
  mechanisms: [
    chartColumnMechanism,
    chartBarMechanism,
    chartLineMechanism,
    chartAreaMechanism,
    chartPieOfPieMechanism,
    chartBarOfPieMechanism,
    chartPieMechanism,
    chartDoughnutMechanism,
    chartStockMechanism,
    chartRadarMechanism,
    chartBubbleMechanism,
    chartScatterMechanism,
    chartPlaceholderMechanism,
    chartDataTableMechanism,
    chartAnalysisLinesMechanism,
    chartDateAxisMechanism,
    chartDataLabelsMechanism,
    chartTrendlineMechanism,
    chartErrorBarsMechanism,
    chartMarkersAndPointsMechanism,
  ] as const,

  *bind(
    input: CapabilityInput,
    context: CapabilityParseContext,
  ): ResolveWork<BoundObjectCapability> {
    const placeholder = context.placeholder;
    if (placeholder !== undefined) {
      const role = placeholder.nativeRef.type;
      if (!compatiblePlaceholderRoles.chart.has(role)) {
        fail(
          "incompatible-placeholder-content",
          `Chart cannot be bound to ${role} placeholder`,
        );
      }
    }
    if (input.children.length > 0) {
      fail(
        "unsupported-children",
        "Chart does not accept children; chart text and data should be passed in groups",
      );
    }
    const unknown = Object.keys(input.props).find(
      (key) => !chartAllowedPropKeys.includes(key),
    );
    if (unknown !== undefined) {
      fail(
        "unknown-parameter",
        `Chart contains unimplemented parameter ${unknown}`,
      );
    }

    const allowedStyleKeys = new Set<string>(chartStyleKeys);
    const contract = parseCapabilityLayoutContract({
      nativeKind: "graphicFrame",
      props: input.props,
      allowedStyleKeys,
      allowPadding: false,
      path: context.path,
    });

    const requestedName = parseOptionalName(input.props["name"]);
    if (requestedName !== undefined) {
      parseChartXmlTextBySchema(requestedName, "name");
    }
    const morphKey = parseMorphKey(input.props["morphKey"]);
    const link = parseLinkTarget(input.props["link"]);

    const { axes, groups, blanks, dataTable } = resolveChartTopology(
      input.props,
    );
    const series = groups.flatMap(
      (
        group,
      ): readonly (
        | ParsedChartSeries
        | ParsedScatterSeries
        | ParsedBubbleSeries
      )[] => group.series,
    );
    const categorySeries = series.filter(
      (item): item is ParsedChartSeries => "categories" in item,
    );
    const categories = categorySeries[0]?.categories ?? [];
    const categoryCount = Math.max(
      0,
      ...categorySeries.map((item) => item.categories.length),
    );

    const placeholderGeometry =
      placeholder === undefined
        ? undefined
        : resolvePlaceholderGeometry(placeholder, input.props);
    const placeholderWidth =
      typeof placeholderGeometry?.width === "number"
        ? placeholderGeometry.width
        : undefined;
    const placeholderHeight =
      typeof placeholderGeometry?.height === "number"
        ? placeholderGeometry.height
        : undefined;
    const declaredWidth = placeholderWidth ?? contract.explicitPixelSize?.width;
    const declaredHeight =
      placeholderHeight ?? contract.explicitPixelSize?.height;
    const rawX = placeholderGeometry?.x;
    const rawY = placeholderGeometry?.y;
    const declaredX =
      rawX !== undefined ? parseChartCoordinateBySchema(rawX, "x") : undefined;
    const declaredY =
      rawY !== undefined ? parseChartCoordinateBySchema(rawY, "y") : undefined;

    const declaredLegend = parseChartLegendBySchema(input.props["legend"]);
    const legend =
      typeof declaredLegend === "string"
        ? { position: declaredLegend }
        : declaredLegend === false || declaredLegend === undefined
          ? undefined
          : {
              ...declaredLegend,
              position: declaredLegend.position ?? ("right" as const),
            };
    const checkedPlotArea = parseChartPlotAreaBySchema(input.props["plotArea"]);
    const title = parseChartTitleBySchema(input.props["title"], "title");

    const colorMap = colorMapSchema
      .optional()
      .safeParse(input.props["colorMapOverride"]);
    if (!colorMap.success) {
      fail(
        "invalid-prop",
        "Chart.colorMapOverride must be a complete 12-slot color map",
        zodIssueField(colorMap.error.issues[0], "colorMapOverride"),
      );
    }

    const themeOverride = themeOverrideSchema
      .optional()
      .safeParse(input.props["themeOverride"]);
    if (!themeOverride.success) {
      fail(
        "invalid-prop",
        themeOverride.error.issues[0]?.message ?? "Invalid Chart.themeOverride",
        zodIssueField(themeOverride.error.issues[0], "themeOverride"),
      );
    }
    const parsed: ParsedChart = {
      ...(themeOverride.data === undefined
        ? {}
        : { themeOverride: themeOverride.data }),
      ...(colorMap.data === undefined
        ? {}
        : { colorMapOverride: colorMap.data }),
      axes,
      hasExplicitAxes: input.props["axes"] !== undefined,
      groups,
      series,
      categories,
      categoryCount,
      ...(dataTable === undefined ? {} : { dataTable }),
      contract,
      ...(requestedName === undefined ? {} : { name: requestedName }),
      ...(title === undefined ? {} : { title }),
      ...(blanks === undefined ? {} : { displayBlanksAs: blanks }),
      ...(morphKey === undefined ? {} : { morphKey }),
      ...(link === undefined ? {} : { link }),
      ...(declaredX === undefined ? {} : { declaredX }),
      ...(declaredY === undefined ? {} : { declaredY }),
      ...(declaredWidth === undefined ? {} : { declaredWidth }),
      ...(declaredHeight === undefined ? {} : { declaredHeight }),
      ...(legend === undefined ? {} : { legend }),
      ...(checkedPlotArea === undefined ? {} : { plotArea: checkedPlotArea }),
      ...(input.props["style"] === undefined
        ? {}
        : { style: input.props["style"] as TextStyle & LayoutStyle }),
    };

    const authorId =
      typeof input.props["id"] === "string" ? input.props["id"] : undefined;
    const motionProps: Readonly<Record<string, unknown>> = pickMotionProps(
      input.props,
    );

    const theme =
      parsed.colorMapOverride === undefined &&
      parsed.themeOverride === undefined
        ? context.theme
        : context.theme.withNativeOverrides(
            parsed.themeOverride,
            parsed.colorMapOverride,
          );
    const {
      textStyles,
      resourceClaims,
      fontUses,
      fontUsages,
      missingGlyphErrors,
    } = yield* chartResourceClaims(parsed, theme);
    const native: BoundObjectNativeCollaboration = {
      ...(morphKey === undefined ? {} : { morphKey }),
      ...(requestedName === undefined ? {} : { hasExplicitName: true }),
      ...(link === undefined ? {} : { link }),
    };

    return {
      contract,
      ...(morphKey !== undefined ||
      requestedName !== undefined ||
      link !== undefined
        ? { native }
        : {}),
      measureLayout(
        request: CapabilityLayoutRequest,
      ): CapabilityLayoutMeasurement {
        const width =
          request.availableWidth ??
          declaredWidth ??
          (declaredHeight === undefined ? 320 : declaredHeight * (16 / 9));
        const height = declaredHeight ?? width * (9 / 16);
        return {
          width,
          height,
          minContentWidth: declaredWidth ?? 0,
          minContentHeight: declaredHeight ?? 0,
        };
      },
      resolve(resolveContext: ObjectResolveContext): ObjectResolution {
        const x = parseChartCoordinateBySchema(
          resolveContext.layoutBox?.x ?? declaredX ?? 0,
          "x",
        );
        const y = parseChartCoordinateBySchema(
          resolveContext.layoutBox?.y ?? declaredY ?? 0,
          "y",
        );
        const rawBoxWidth =
          resolveContext.layoutBox?.width ??
          declaredWidth ??
          (declaredHeight === undefined ? 320 : declaredHeight * (16 / 9));
        const rawBoxHeight =
          resolveContext.layoutBox?.height ??
          declaredHeight ??
          rawBoxWidth * (9 / 16);
        const width = parseChartExtentBySchema(rawBoxWidth, "width");
        const height = parseChartExtentBySchema(rawBoxHeight, "height");
        const box: Rect = { x, y, width, height };

        const plot = parsed.plotArea?.layout;
        if (
          plot !== undefined &&
          (plot.left + plot.width > box.width ||
            plot.top + plot.height > box.height)
        ) {
          fail(
            "invalid-plot-area",
            "Chart.plotArea.layout must be inside the chart box",
            "plotArea.layout",
          );
        }

        for (const [field, layout] of [
          [
            "title",
            typeof parsed.title === "object" ? parsed.title.layout : undefined,
          ],
          ["legend", parsed.legend?.layout],
        ] as const) {
          if (
            layout !== undefined &&
            (layout.left >= box.width ||
              layout.top >= box.height ||
              layout.left + (layout.width ?? 0) > box.width ||
              layout.top + (layout.height ?? 0) > box.height)
          ) {
            fail(
              "invalid-coordinate",
              `Chart.${field}.layout must be inside the chart box`,
              `${field}.layout`,
            );
          }
        }
        const name =
          resolveContext.morphName ??
          requestedName ??
          placeholder?.layoutPlaceholder?.name ??
          `Chart ${resolveContext.id - 1}`;
        parseChartXmlTextBySchema(name, "name");

        const annotations = motionAnnotations(motionProps, {
          kind: "chart",
          name,
          ...(authorId === undefined ? {} : { authorId }),
          textBody: false,
          // Chart ranges own their gridLegend step; a chart has no whole-text fill/background flag.
          filled: false,
          box,
          rotationDegrees: 0,
          chartSeriesPointCounts: parsed.series.map((item) =>
            "x" in item ? item.x.length : item.values.length,
          ),
        });
        validateChartColors(parsed, theme);
        const usesCategoryLabelRange = chartUsesCategoryLabelRange(parsed);

        const primaryMechanism =
          placeholder !== undefined
            ? chartPlaceholderMechanism
            : chartMechanismsByKind[parsed.groups[0]?.kind ?? "column"];
        const resolvedModel: ResolvedChartModel = {
          parsed,
          box,
          name,
          textStyles,
          theme,
          fontUses,
          missingGlyphErrors,
          ...(placeholder === undefined
            ? {}
            : { placeholder: placeholder.nativeRef }),
        };

        return {
          observation: {
            id: resolveContext.id,
            kind: "chart",
            name,
            box,
          },
          extensions: usesCategoryLabelRange ? ["c15"] : [],
          ...(annotations.length === 0 ? {} : { annotations }),
          resourceClaims,
          ...(fontUsages.length === 0 ? {} : { fontUsages }),
          emit(emitContext: EmitContext): EmitOutput {
            return primaryMechanism.emit(resolvedModel, emitContext);
          },
          paint(paintContext: PaintContext): PaintOutput {
            return primaryMechanism.paint(resolvedModel, paintContext);
          },
        };
      },
    };
  },
} satisfies ObjectCapabilityModule;

const generalNumberCharacters = "0123456789.,-+eE";
const dateNameCharacters =
  "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz";
// When simplified Chinese LCID is explicitly specified, date names use localized glyphs instead of English characters.
const dateNameCharactersByLocale: Readonly<Record<string, string>> = {
  "0804": "星期日一二三四五六七八九十年月",
};
const numberFormatLiteralCharacters = new Set("$+():^'{}<=>-/!&~ ");

function dateNameCharactersForLocale(
  locale: string | undefined,
): string | undefined {
  if (locale === undefined) return dateNameCharacters;
  const languageId = /^(?:0x)?([\da-f]{1,4})(?:,.*)?$/iu.exec(locale)?.[1];
  if (languageId === undefined) return undefined;
  const normalizedLanguageId = languageId.padStart(4, "0").toUpperCase();
  if (normalizedLanguageId === "0409") return dateNameCharacters;
  // Locales explicitly specified without registered name glyphs do not masquerade as English.
  return dateNameCharactersByLocale[normalizedLanguageId];
}

function hasDigitPlaceholderAfter(
  format: readonly string[],
  start: number,
): boolean {
  for (let index = start; index < format.length; index += 1) {
    const character = format[index]!;
    if (character === ";") return false;
    if (character === '"') {
      index += 1;
      while (index < format.length && format[index] !== '"') index += 1;
      continue;
    }
    if (character === "\\" || character === "_") {
      index += 1;
      continue;
    }
    if (character === "[") {
      while (index < format.length && format[index] !== "]") index += 1;
      continue;
    }
    if (character === "0" || character === "#" || character === "?") {
      return true;
    }
  }
  return false;
}

/** Claims glyphs that chart number formatting might display, without simulating application-level number formatting at build time. */
function numberLabelCharacters(
  numberFormat: string | undefined,
  percent = false,
): string {
  const characters = new Set<string>();
  const add = (value: string) => {
    for (const character of value) characters.add(character);
  };
  const format = Array.from(numberFormat ?? "");
  const defaultFormat =
    numberFormat === undefined ||
    numberFormat.trim().toLocaleLowerCase("en-US") === "general";
  let hasNumericValue = defaultFormat;
  let hasGeneralValue = defaultFormat;
  let sectionLocale: string | undefined;
  let sectionCount = 1;

  if (defaultFormat) add(generalNumberCharacters);
  for (let index = 0; index < format.length; index += 1) {
    const character = format[index]!;
    if (character === '"') {
      for (index += 1; index < format.length; index += 1) {
        if (format[index] === '"') break;
        characters.add(format[index]!);
      }
      continue;
    }
    if (character === "\\" || character === "*") {
      const following = format[index + 1];
      if (following !== undefined) {
        characters.add(following);
        index += 1;
      }
      continue;
    }
    if (character === "_") {
      index += 1;
      continue;
    }
    if (character === "[") {
      const end = format.indexOf("]", index + 1);
      if (end < 0) continue;
      const directive = format.slice(index + 1, end).join("");
      if (directive.startsWith("$")) {
        const currencyAndLocale = directive.slice(1);
        const separator = currencyAndLocale.indexOf("-");
        const currency =
          separator < 0
            ? currencyAndLocale
            : currencyAndLocale.slice(0, separator);
        add(currency);
        sectionLocale =
          separator < 0 ? undefined : currencyAndLocale.slice(separator + 1);
      } else if (/^[hms]+$/iu.test(directive)) {
        hasNumericValue = true;
      }
      index = end;
      continue;
    }
    if (character === ";") {
      sectionCount += 1;
      if (sectionCount > 3) break;
      sectionLocale = undefined;
      continue;
    }
    if (character === "0" || character === "#" || character === "?") {
      if (character === "?") characters.add(" ");
      hasNumericValue = true;
      continue;
    }
    if (character === ",") {
      if (hasDigitPlaceholderAfter(format, index + 1))
        characters.add(character);
      continue;
    }
    if (character === "." || character === "%") {
      characters.add(character);
      continue;
    }
    if (character === "A" || character === "a") {
      const amPm = format.slice(index, index + 5).join("");
      const amPmHalf = format.slice(index, index + 3).join("");
      if (/^am\/pm$/iu.test(amPm)) {
        add(amPm.replace("/", ""));
        index += 4;
        continue;
      }
      if (/^a\/p$/iu.test(amPmHalf)) {
        add(amPmHalf.replace("/", ""));
        index += 2;
        continue;
      }
    }
    if (/[yYmdDhHsS]/u.test(character)) {
      let end = index + 1;
      while (
        end < format.length &&
        format[end]!.toLocaleLowerCase("en-US") ===
          character.toLocaleLowerCase("en-US")
      ) {
        end += 1;
      }
      const width = end - index;
      hasNumericValue = true;
      if (
        (character.toLocaleLowerCase("en-US") === "m" ||
          character.toLocaleLowerCase("en-US") === "d") &&
        width >= 3
      ) {
        const dateNames = dateNameCharactersForLocale(sectionLocale);
        if (dateNames !== undefined) add(dateNames);
      }
      index = end - 1;
      continue;
    }
    if (character === "G" || character === "g") {
      const general = format.slice(index, index + 7).join("");
      if (
        general.toLocaleLowerCase("en-US") === "general" &&
        (format[index + 7] === undefined || !/[a-z]/iu.test(format[index + 7]!))
      ) {
        add(generalNumberCharacters);
        hasNumericValue = true;
        hasGeneralValue = true;
        index += 6;
        continue;
      }
    }
    if (character === "E" || character === "e") {
      const sign = format[index + 1];
      if (
        (sign === "+" || sign === "-") &&
        hasDigitPlaceholderAfter(format, index + 2)
      ) {
        add(character + sign);
        hasNumericValue = true;
        index += 1;
        continue;
      }
    }
    if (numberFormatLiteralCharacters.has(character)) {
      characters.add(character);
      continue;
    }
    if (/[1-9]/u.test(character) || character.codePointAt(0)! > 0x7f) {
      characters.add(character);
    }
  }

  if (hasNumericValue) {
    add("0123456789");
    if (sectionCount === 1) characters.add("-");
  }
  if (hasGeneralValue) add("+eE");
  if (percent && numberFormat === undefined) characters.add("%");
  return [...characters].join("");
}

function effectiveSeriesLabels(
  group: ParsedChartGroup,
  series: ParsedChartSeries | ParsedScatterSeries | ParsedBubbleSeries,
): false | ChartDataLabelSettings | undefined {
  return mergeDataLabels(group.dataLabels, series.dataLabels);
}

function effectivePointLabels(
  group: ParsedChartGroup,
  series: ParsedChartSeries | ParsedScatterSeries | ParsedBubbleSeries,
  index: number,
): false | ChartDataLabelSettings | undefined {
  return mergeDataLabels(
    effectiveSeriesLabels(group, series),
    series.points?.[index]?.dataLabels,
  );
}

function pointDataLabelTexts(
  group: ParsedChartGroup,
  series: ParsedChartSeries | ParsedScatterSeries | ParsedBubbleSeries,
  labels: ChartDataLabelSettings,
  index: number,
): string[] {
  if (labels.text !== undefined) return [labels.text];
  if (group.kind === "scatter" || group.kind === "bubble") {
    const scatter = series as ParsedScatterSeries;
    const texts: string[] = [];
    const numericText = () =>
      numberLabelCharacters(labels.numberFormat, labels.percent === true);
    if (labels.seriesName === true) {
      texts.push(scatter.name);
    }
    if (
      (labels.value === true || labels.percent === true) &&
      scatter.y[index] !== null &&
      scatter.y[index] !== undefined
    ) {
      texts.push(numericText());
    }
    if (
      labels.xValue === true &&
      scatter.x[index] !== null &&
      scatter.x[index] !== undefined
    ) {
      texts.push(numericText());
    }
    if (labels.separator !== undefined) {
      texts.push(labels.separator);
    }
    return texts;
  }
  const source = series as ParsedChartSeries;
  const aggregate =
    (group.kind === "pieOfPie" || group.kind === "barOfPie") &&
    index === source.values.length;
  if (!aggregate && source.values[index] == null) {
    return [];
  }
  const texts: string[] = [];
  if (labels.seriesName === true) {
    texts.push(series.name);
  }
  if (labels.value === true || labels.percent === true) {
    texts.push(
      numberLabelCharacters(labels.numberFormat, labels.percent === true),
    );
  }
  if (labels.category === true) {
    texts.push(aggregate ? "Other" : source.categories[index]!);
  }
  if (labels.separator !== undefined) {
    texts.push(labels.separator);
  }
  return texts;
}

function seriesDataLabelTexts(
  group: ParsedChartGroup,
  series: ParsedChartSeries | ParsedScatterSeries | ParsedBubbleSeries,
): string[] {
  const count =
    "x" in series
      ? series.x.length
      : series.values.length +
        (group.kind === "pieOfPie" || group.kind === "barOfPie" ? 1 : 0);
  const texts: string[] = [];
  for (let index = 0; index < count; index += 1) {
    const local = series.points?.[index]?.dataLabels;
    // A point with local styling or custom text has its own font and glyph claims.
    if (
      local === false ||
      local?.style !== undefined ||
      local?.text !== undefined
    )
      continue;
    const labels = effectivePointLabels(group, series, index);
    if (labels)
      texts.push(...pointDataLabelTexts(group, series, labels, index));
  }
  return texts;
}

function groupDataLabelTexts(group: ParsedChartGroup): string[] {
  return group.series.flatMap((series) =>
    series.dataLabels && series.dataLabels.style !== undefined
      ? []
      : seriesDataLabelTexts(group, series),
  );
}

function mergeTextStyle(
  base: TextStyle | undefined,
  override: TextStyle,
): TextStyle {
  return { ...base, ...override };
}

function titleParts(
  value: ChartTitle | undefined,
): { readonly text: string; readonly style?: TextStyle } | undefined {
  if (value === undefined) return undefined;
  if (typeof value === "string") return { text: value };
  return {
    text: value.text,
    ...(value.style === undefined ? {} : { style: value.style }),
  };
}

function validateChartColors(parsed: ParsedChart, theme: ThemeContext): void {
  const checkColor = (color: ColorValue | undefined) => {
    if (color !== undefined) theme.resolveColor(color);
  };
  const checkFill = (fill: ChartFill | undefined) => {
    if (fill === undefined || fill === "none") return;
    if (isTextGradient(fill))
      resolveGradientSpec(theme, fill, undefined, "fill");
    else checkColor(fill);
  };
  const checkLine = (line: boolean | ChartLine | undefined) => {
    if (typeof line === "object") checkColor(line.color);
  };
  for (const frame of [
    parsed.plotArea,
    parsed.legend,
    typeof parsed.title === "object" ? parsed.title : undefined,
  ]) {
    if (frame === undefined) continue;
    if (frame.border !== "none") checkLine(frame.border);
    if (isTextGradient(frame.fill)) {
      for (const stop of frame.fill.stops) checkColor(stop.color);
    } else if (frame.fill !== "none") checkColor(frame.fill);
  }
  const checkMarker = (marker: boolean | ChartMarker | undefined) => {
    if (typeof marker === "object") {
      checkFill(marker.fill);
      checkLine(marker.line);
    }
  };
  const checkLabels = (
    dataLabels: false | ChartDataLabelSettings | undefined,
  ) => {
    if (!dataLabels) return;
    checkLine(dataLabels.leaderLines);
    if (dataLabels.style !== undefined)
      validateTextStyle(dataLabels.style, theme);
  };

  const checkCommonSeries = (
    series: ParsedChartSeries | ParsedScatterSeries | ParsedBubbleSeries,
  ) => {
    checkFill(series.color);
    checkLine(series.line);
    checkMarker(series.marker);
    checkLabels(series.dataLabels);
    for (const point of Object.values(series.points ?? {})) {
      checkFill(point.color);
      checkLine(point.line);
      checkMarker(point.marker);
      checkLabels(point.dataLabels);
    }
    for (const trendline of series.trendlines ?? []) {
      checkLine(trendline.line);
    }
  };

  for (const { spec } of parsed.axes) {
    checkLine(spec.line);
    checkLine(spec.gridlines);
    checkLine(spec.minorGridlines);
  }
  checkLine(parsed.dataTable?.line);
  for (const group of parsed.groups) {
    if ("seriesLines" in group) checkLine(group.seriesLines);
    if (
      group.kind === "line" ||
      group.kind === "area" ||
      group.kind === "stock"
    )
      checkLine(group.dropLines);
    if (group.kind === "line" || group.kind === "stock") {
      checkLine(group.hiLowLines);
      if (typeof group.upDownBars === "object") {
        for (const bar of [group.upDownBars.up, group.upDownBars.down]) {
          checkFill(bar?.fill);
          if (bar?.border !== "none") checkLine(bar?.border);
        }
      }
    }
    checkLabels(group.dataLabels);
    if (group.kind === "scatter" || group.kind === "bubble") {
      for (const series of group.series) {
        checkCommonSeries(series);
        checkLine(series.errorBars?.x?.line);
        checkLine(series.errorBars?.y?.line);
      }
    } else {
      for (const series of group.series) {
        checkCommonSeries(series);
        checkLine(series.errorBars?.line);
      }
    }
  }
}

function* chartResourceClaims(
  parsed: ParsedChart,
  theme: ThemeContext,
): ResolveWork<{
  readonly textStyles: ChartTextStyleXml;
  readonly resourceClaims: readonly TextResourceClaim[];
  readonly fontUses: readonly FontEmbeddingUse[];
  readonly fontUsages: readonly CapabilityFontUsageClaim[];
  readonly missingGlyphErrors: readonly MissingGlyphIssue[];
}> {
  const categoryLabels = new Map<string, readonly string[]>();
  for (const group of parsed.groups) {
    if (
      group.kind === "scatter" ||
      group.kind === "bubble" ||
      isCircularGroup(group)
    ) {
      continue;
    }
    categoryLabels.set(group.axes.category.name, group.data.categories);
  }
  const dataLabelText = parsed.groups.flatMap((group) =>
    group.dataLabels !== undefined &&
    group.dataLabels !== false &&
    group.dataLabels.style !== undefined
      ? []
      : groupDataLabelTexts(group),
  );
  const labels =
    parsed.legend === undefined ? [] : collectLegendEntries(parsed, theme);
  // Keep editable workbook names and categories in the default font subset.
  const chartText = [
    ...parsed.series.flatMap((series) =>
      "categories" in series ? series.categories : [],
    ),
    ...parsed.series.map(({ name }) => name),
    ...(parsed.legend?.style === undefined
      ? labels
          .filter((label) => label.style === undefined)
          .map(({ label }) => label)
      : []),
    ...dataLabelText,
  ];
  const percentStacked = parsed.groups.some(
    (group) =>
      (group.kind === "column" ||
        group.kind === "bar" ||
        group.kind === "line" ||
        group.kind === "area") &&
      group.stacking === "percent",
  );
  const axisCharacters = (spec: ChartAxis, name: string): readonly string[] =>
    spec.visible === false
      ? []
      : spec.kind === "date"
        ? (categoryLabels.get(name) ?? [])
        : [
            numberLabelCharacters(
              spec.kind === "value" ? spec.numberFormat : undefined,
              percentStacked,
            ),
          ];
  for (const axis of parsed.axes) {
    const { spec, name } = axis;
    if (axis.kind === "category" && spec.kind === "date")
      categoryLabels.set(
        name,
        buildCategoryAxisScale(axis, parsed.groups).categories,
      );
    if (
      spec.kind !== "category" &&
      spec.visible !== false &&
      spec.style === undefined
    )
      chartText.push(...axisCharacters(spec, name));
  }
  const chartStyle = textOnlyChartStyle(parsed.style);
  const chart = yield* writeChartTextProperties(
    chartStyle,
    chartText,
    "Chart.style",
    theme,
  );
  const resourceClaims: TextResourceClaim[] = [...chart.resourceClaims];
  const fontUses: FontEmbeddingUse[] = chart.fontUses.map((use) => ({
    ...use,
    path: "Chart.style",
  }));
  const fontUsages: CapabilityFontUsageClaim[] = [...chart.fontUsages];
  const missingGlyphErrors: MissingGlyphIssue[] = [...chart.missingGlyphErrors];
  const textStyles: {
    chart: string;
    title?: { text: string; properties: string };
    dataTable?: string;
    legend?: string;
    legendEntries?: Map<number, string>;
    displayUnitLabels?: Map<string, string>;
    axisTitles?: Map<string, string>;
    axisStyles?: Map<string, string>;
    groupDataLabels?: Map<number, string>;
    seriesDataLabels?: Map<number, string>;
    pointLabels?: Map<string, PointLabelXml>;
    trendlineLabels?: Map<string, PointLabelXml>;
  } = { chart: chart.xml };
  function* textProperties(
    style: TextStyle,
    texts: readonly string[],
    path: string,
  ): ResolveWork<string> {
    const output = yield* writeChartTextProperties(style, texts, path, theme);
    resourceClaims.push(...output.resourceClaims);
    fontUses.push(...output.fontUses.map((use) => ({ ...use, path })));
    fontUsages.push(...output.fontUsages);
    missingGlyphErrors.push(...output.missingGlyphErrors);
    return output.xml;
  }
  if (parsed.dataTable !== undefined) {
    const texts = dataTableRows(parsed).flatMap(({ series, headers }) => [
      series.name,
      ...headers,
      ...series.values.map((v) => (v === null ? "" : String(v))),
    ]);
    textStyles.dataTable = yield* textProperties(
      { ...chartStyle, ...parsed.dataTable.style },
      texts,
      "Chart.dataTable.style",
    );
  }
  if (parsed.legend !== undefined) {
    const legend = parsed.legend;
    const legendTextStyle = { ...chartStyle, ...legend.style };
    if (legend.style !== undefined) {
      textStyles.legend = yield* textProperties(
        legendTextStyle,
        labels
          .filter((entry) => entry.style === undefined)
          .map(({ label }) => label),
        "Chart.legend.style",
      );
    }
    for (const [index, entry] of Object.entries(legend.entries ?? {})) {
      if (entry.style === undefined) continue;
      textStyles.legendEntries ??= new Map();
      const text = labels.find((item) => item.index === Number(index))?.label;
      textStyles.legendEntries.set(
        Number(index),
        yield* textProperties(
          { ...legendTextStyle, ...entry.style },
          text === undefined ? [] : [text],
          `Chart.legend.entries.${index}.style`,
        ),
      );
    }
  }
  const chartTitle = titleParts(parsed.title);
  if (chartTitle !== undefined) {
    const output = yield* writeChartTitle(
      chartTitle.text,
      mergeTextStyle(chartStyle, chartTitle.style ?? {}),
      "Chart.title",
      theme,
    );
    textStyles.title = { text: output.titleTextXml, properties: output.xml };
    resourceClaims.push(...output.resourceClaims);
    fontUses.push(
      ...output.fontUses.map((use) => ({ ...use, path: "Chart.title" })),
    );
    fontUsages.push(...output.fontUsages);
    missingGlyphErrors.push(...output.missingGlyphErrors);
  }
  for (const { name, spec, titleRotationDegrees } of parsed.axes) {
    if (spec.style !== undefined) {
      const output = yield* writeChartTextProperties(
        mergeTextStyle(chartStyle, spec.style),
        spec.kind === "category"
          ? (categoryLabels.get(name) ?? [])
          : axisCharacters(spec, name),
        `Chart.axes.${name}.style`,
        theme,
      );
      textStyles.axisStyles ??= new Map();
      textStyles.axisStyles.set(name, output.xml);
      resourceClaims.push(...output.resourceClaims);
      fontUses.push(
        ...output.fontUses.map((use) => ({
          ...use,
          path: `Chart.axes.${name}.style`,
        })),
      );
      fontUsages.push(...output.fontUsages);
      missingGlyphErrors.push(...output.missingGlyphErrors);
    }
    if (
      spec.kind === "value" &&
      typeof spec.displayUnits === "object" &&
      spec.displayUnits.title !== undefined
    ) {
      const title = spec.displayUnits.title;
      const path = `Chart.axes.${name}.displayUnits.title`;
      const out = yield* writeChartTitle(
        title,
        mergeTextStyle(chartStyle, spec.style ?? {}),
        path,
        theme,
      );
      textStyles.displayUnitLabels ??= new Map();
      textStyles.displayUnitLabels.set(name, out.titleTextXml + out.xml);
      resourceClaims.push(...out.resourceClaims);
      fontUses.push(...out.fontUses.map((use) => ({ ...use, path })));
      fontUsages.push(...out.fontUsages);
      missingGlyphErrors.push(...out.missingGlyphErrors);
    }
    const axisTitle = titleParts(spec.title);
    if (axisTitle !== undefined) {
      const output = yield* writeChartTitle(
        axisTitle.text,
        mergeTextStyle(
          mergeTextStyle(chartStyle, spec.style ?? {}),
          axisTitle.style ?? {},
        ),
        `Chart.axes.${name}.title`,
        theme,
        titleRotationDegrees,
      );
      textStyles.axisTitles ??= new Map();
      textStyles.axisTitles.set(
        name,
        `<c:title>${output.titleTextXml}<c:overlay val="0"/>${output.xml}</c:title>`,
      );
      resourceClaims.push(...output.resourceClaims);
      fontUses.push(
        ...output.fontUses.map((use) => ({
          ...use,
          path: `Chart.axes.${name}.title`,
        })),
      );
      fontUsages.push(...output.fontUsages);
      missingGlyphErrors.push(...output.missingGlyphErrors);
    }
  }
  function* writeLabelStyle(
    style: TextStyle,
    texts: readonly string[],
    path: string,
    customText?: string,
  ): ReturnType<typeof writeChartTextProperties> {
    const output = yield* writeChartTextProperties(
      mergeTextStyle(chartStyle, style),
      texts,
      path,
      theme,
      customText,
    );
    resourceClaims.push(...output.resourceClaims);
    fontUses.push(...output.fontUses.map((use) => ({ ...use, path })));
    fontUsages.push(...output.fontUsages);
    missingGlyphErrors.push(...output.missingGlyphErrors);
    return output;
  }
  for (const [groupIndex, group] of parsed.groups.entries()) {
    const groupLabels = group.dataLabels;
    if (groupLabels && groupLabels.style !== undefined) {
      textStyles.groupDataLabels ??= new Map();
      textStyles.groupDataLabels.set(
        groupIndex,
        (yield* writeLabelStyle(
          groupLabels.style,
          groupDataLabelTexts(group),
          `Chart.groups[${groupIndex}].dataLabels.style`,
        )).xml,
      );
    }
    for (const series of group.series) {
      for (const [index, trendline] of (series.trendlines ?? []).entries()) {
        const label = trendline.label;
        if (label === undefined) continue;
        const model =
          label.text !== undefined
            ? undefined
            : fitTrendline(
                "x" in series
                  ? collectScatterFitPoints(series.x, series.y)
                  : collectCategoryFitPoints(
                      series.values,
                      "axes" in group &&
                        "category" in group.axes &&
                        group.axes.category.spec.kind === "date"
                        ? series.categories
                        : undefined,
                    ),
                trendline,
              );
        const texts = trendlineLabelLines(trendline, model).map(
          ({ candidates }) => candidates[0]!,
        );
        const output = yield* writeLabelStyle(
          label.style ?? {},
          texts,
          `Chart.groups[${groupIndex}].series[${series.groupSeriesIndex}].trendlines[${index}].label`,
          label.text,
        );
        textStyles.trendlineLabels ??= new Map();
        textStyles.trendlineLabels.set(`${series.seriesIndex}:${index}`, {
          properties: output.xml,
          ...(output.customTextXml === undefined
            ? {}
            : { customText: output.customTextXml }),
        });
      }
      const localSeriesLabels = series.dataLabels;
      const seriesLabels = effectiveSeriesLabels(group, series);
      if (
        localSeriesLabels &&
        localSeriesLabels.style !== undefined &&
        seriesLabels
      ) {
        const texts = seriesDataLabelTexts(group, series);
        textStyles.seriesDataLabels ??= new Map();
        textStyles.seriesDataLabels.set(
          series.seriesIndex,
          (yield* writeLabelStyle(
            seriesLabels.style ?? {},
            texts,
            `Chart.groups[${groupIndex}].series[${series.groupSeriesIndex}].dataLabels.style`,
          )).xml,
        );
      }
      for (const [pointIndex, point] of Object.entries(series.points ?? {})) {
        const local = point.dataLabels;
        if (!local || (local.style === undefined && local.text === undefined)) {
          continue;
        }
        const index = Number(pointIndex);
        const pointLabels = effectivePointLabels(group, series, index);
        if (pointLabels === undefined || pointLabels === false) continue;
        const output = yield* writeLabelStyle(
          pointLabels.style ?? {},
          pointDataLabelTexts(group, series, pointLabels, index),
          "Chart.dataLabels.point.style",
          pointLabels.text,
        );
        const key = `${series.seriesIndex}:${pointIndex}`;
        textStyles.pointLabels ??= new Map();
        textStyles.pointLabels.set(key, {
          properties: output.xml,
          ...(output.customTextXml === undefined
            ? {}
            : { customText: output.customTextXml }),
        });
      }
    }
  }
  return {
    textStyles,
    resourceClaims,
    fontUses,
    fontUsages,
    missingGlyphErrors,
  };
}

export {
  createChartNode,
  type ChartAxis,
  type ChartAxisCrossing,
  type ChartAxisPosition,
  type ChartAxisReferences,
  type ChartDisplayUnit,
  type ChartDisplayUnits,
  type ChartDateAxis,
  type IsoDateString,
  type ChartTimeUnit,
  type DateCategoryData,
  type ChartCategoryAxis,
  type ChartCategoryAxisReferences,
  type ChartCustomErrorBars,
  type ChartDataLabelOverride,
  type ChartDataLabels,
  type ChartDisplayBlanksAs,
  type ChartErrorBarInclude,
  type ChartErrorBars,
  type ChartErrorBarValues,
  type ChartGroup,
  type ChartGroupData,
  type ChartKind,
  type ChartLine,
  type ChartLineDash,
  type ChartMarker,
  type ChartMarkerSymbol,
  type ChartNode,
  type ChartPoint,
  type ChartProps,
  type MarkerScatterPoint,
  type LineScatterPoint,
  type MarkerScatterSeries,
  type LineScatterSeries,
  type LineChartPoint,
  type AreaChartPoint,
  type LineChartSeries,
  type StackedLineChartSeries,
  type AreaChartSeries,
  type StackedAreaChartSeries,
  type CircularChartPoint,
  type CircularChartSeries,
  type BarColumnChartPoint,
  type BarColumnChartSeries,
  type StackedBarColumnChartSeries,
  type ChartSeriesDataLabelOverride,
  type ChartTextStyle,
  type ChartTickLabelPosition,
  type ChartTickMark,
  type ChartFill,
  type ChartFrameLayout,
  type ChartLegend,
  type ChartLegendConfig,
  type ChartLegendEntryConfig,
  type ChartLegendPosition,
  type ChartManualRect,
  type ChartAnalysisLine,
  type ChartUpDownBarStyle,
  type ChartUpDownBars,
  type ChartDataTable,
  type ChartPlotArea,
  type ChartTitle,
  type ChartTrendline,
  type ChartTrendlineType,
  type ChartValueAxis,
  type ChartXYAxisReferences,
  type ColumnOrBarChartGroup,
  type PieOfPieChartGroup,
  type BarOfPieChartGroup,
  type OfPieSplit,
  type OfPieSummarySlice,
  type DoughnutChartGroup,
  type IndependentCategoryData,
  type IndependentCategorySeries,
  type ChartAxes,
  type LineChartGroup,
  type AreaChartGroup,
  type LineOrAreaChartGroup,
  type PieChartGroup,
  type StockChartGroup,
  type StockSeries,
  type RadarChartGroup,
  type RadarChartSeries,
  type FilledRadarChartSeries,
  type RadarChartPoint,
  type FilledRadarChartPoint,
  type PolarCategoryAxis,
  type PolarValueAxis,
  type BubbleChartGroup,
  type BubbleChartPoint,
  type BubbleChartSeries,
  type ScatterChartGroup,
  type ScatterChartPoint,
  type ScatterChartSeries,
  type ScatterData,
  type ScatterDataLabelOverride,
  type ScatterDataLabels,
  type ScatterErrorBars,
  type ScatterLine,
  type SharedCategoryData,
} from "./chart-declaration.ts";
