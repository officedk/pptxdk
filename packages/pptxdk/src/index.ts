import { documentCapabilities } from "@pptxdk/core";
import { codegen, emit, importPptx } from "@pptxdk/core";
import { slideBackgroundCapability } from "@pptxdk/core/capabilities/slide-background";
import type { CommonNode as DocumentCommonNode } from "@pptxdk/core/kernel";
import {
  CodegenError,
  codegenDiagnosticCodeSchema,
  codegenDiagnosticSchema,
  codegenOptionsSchema,
  codegenTargetSchema,
  type CodegenDiagnostic,
  type CodegenDiagnosticCode,
  type CodegenEntryName,
  type CodegenFileContent,
  type CodegenOptions,
  type CodegenResult,
  type CodegenTarget,
} from "@pptxdk/core/stages";
import {
  ImportError,
  cascadedOmissionSchema,
  editabilityLossSchema,
  fatalImportIssueSchema,
  importDiagnosticSchema,
  importLocationSchema,
  importOptionsSchema,
  importReportSchema,
  type CascadedOmission,
  type EditabilityLoss,
  type FatalImportIssue,
  type ImportDiagnostic,
  type ImportLocation,
  type ImportOptions,
  type ImportReport,
  type ImportResult,
} from "@pptxdk/core/stages";
import type { PreviewOptions, PreviewResult } from "@pptxdk/preview";
import type { ReactNode } from "react";

import { createResolver } from "./bundled-fonts.ts";
import { createStagePipeline, prepareDocumentInput } from "./compose.ts";

const pipeline = createStagePipeline(createResolver(documentCapabilities));

export { codegen };

export {
  CodegenError,
  codegenDiagnosticCodeSchema,
  codegenDiagnosticSchema,
  codegenOptionsSchema,
  codegenTargetSchema,
};
export type {
  CodegenDiagnostic,
  CodegenDiagnosticCode,
  CodegenEntryName,
  CodegenFileContent,
  CodegenOptions,
  CodegenResult,
  CodegenTarget,
};

export { importPptx };

export {
  ImportError,
  cascadedOmissionSchema,
  editabilityLossSchema,
  fatalImportIssueSchema,
  importDiagnosticSchema,
  importLocationSchema,
  importOptionsSchema,
  importReportSchema,
};
export type {
  CascadedOmission,
  EditabilityLoss,
  FatalImportIssue,
  ImportDiagnostic,
  ImportLocation,
  ImportOptions,
  ImportReport,
  ImportResult,
};

/**
 * Resolves an editable document or JSX into an immutable Resolution.
 */
export const resolve = pipeline.resolve;

/**
 * Emits a PPTX archive and BuildReport from an existing Resolution.
 */
export { emit };

/**
 * Default one-call build supporting both JSX elements and plain CommonNode documents.
 */
export const build = pipeline.build;

/**
 * Default static preview supporting both JSX elements and plain CommonNode documents.
 *
 * Defers loading the rasterizer and React reconciler until `preview()` is actually called.
 */
export async function preview(
  input: ReactNode | DocumentCommonNode,
  options: PreviewOptions = {},
): Promise<PreviewResult> {
  const prepared = prepareDocumentInput(input);
  const { runPreview } = await import("./preview-result.ts");
  return runPreview(prepared, options);
}

export type {
  PreviewNode,
  PreviewOptions,
  PreviewPageResult,
  PreviewResult,
} from "@pptxdk/preview";
export { documentCapabilities, slideBackgroundCapability };

export {
  authorIdSchema,
  backgroundRefSchema,
  backgroundValueSchema,
  borderObjectSchema,
  borderStyleSchema,
  borderValueSchema,
  boxShadowValueSchema,
  externalResourceSourceSchema,
  dateTimeFooterPlaceholderSpecSchema,
  footerPlaceholderSpecSchema,
  footerPlaceholdersSchema,
  headerFooterSchema,
  imageBackgroundFitSchema,
  imageBackgroundPositionKeywordSchema,
  imageBackgroundPositionSchema,
  imageBackgroundSchema,
  placeholderSizeSchema,
  resourceSourceSchema,
  AuthorQuery,
  AuthorQueryError,
  BuildError,
  BuildQueryError,
  PreviewPageRangeError,
  buildDiagnosticFontUnavailableReasonSchema,
  buildDiagnosticSchema,
  buildOptionsSchema,
  CapabilityError,
  colorMapOverrideSchema,
  colorMapSchema,
  CommonContainer,
  CommonNode,
  DeckContainer,
  darker,
  defaultColorMap,
  defaultTheme,
  defineTheme,
  emitOptionsSchema,
  extensionSchema,
  fontEmbeddingModeSchema,
  formatBaseline,
  formatBaselineSchema,
  formatSchemeSchema,
  isNativeColorSlot,
  isSchemeColorName,
  isSchemeColorSlot,
  isTheme,
  isThemeFontSlot,
  layoutLengthSchema,
  layoutSpacingSchema,
  layoutStyleSchema,
  lighter,
  linkTargetSchema,
  nativeColorSlots,
  paddingStyleSchema,
  previewErrorSchema,
  previewPlaceholderSchema,
  resolvedMasterSchema,
  resolvedPlaceholderSchema,
  resolvedSlideLayoutSchema,
  resolveOptionsSchema,
  RichTextContainer,
  schemeColorNames,
  schemeColorSlots,
  sectionPropsSchema,
  slideBackgroundSchema,
  slideDateTimeValueSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
  SlideContainer,
  SlideLayoutContainer,
  slideLayoutTypeSchema,
  slideLayoutTypeValues,
  SlideMasterContainer,
  targetNameSchema,
  targetSchema,
  targets,
  textStyleSchema,
  themeDataSchema,
  themeFontSlotSchema,
  themeFontSlots,
  themeInputSchema,
  themeOverrideSchema,
  themeSchema,
} from "@pptxdk/core/kernel";
export {
  deckPropsSchema,
  slideLayoutDataPropsSchema,
  slideMasterDataPropsSchema,
  slidePropsSchema,
} from "@pptxdk/core/document";
export { createMorphScope, isMorphKey } from "@pptxdk/core/kernel";
export type {
  DeclarationChild,
  DeclarationContainer,
  DeclarationNode,
  DeclarationText,
} from "@pptxdk/core/kernel";
export type {
  AuthorId,
  AuthorNodeGuard,
  BackgroundRef,
  BackgroundValue,
  BorderObject,
  BorderStyle,
  BorderValue,
  BoxShadowValue,
  BuildDiagnostic,
  BuildDiagnosticFontUnavailableReason,
  BuildOptions,
  BuildReport,
  BuildResult,
  CapabilityModule,
  ColorMap,
  ColorMapOverride,
  ColorValue,
  ContentPlaceholderRole,
  DocumentProps,
  DocumentStyle,
  DocumentUpdate,
  EmitOptions,
  EmitResult,
  EmptyPlaceholderMap,
  Extension,
  ExternalResourceSource,
  Font,
  FontFace,
  FontFaceStyle,
  FontOptions,
  FontReference,
  FontSize,
  FontStyleDescriptor,
  FontUsage,
  FontEmbeddingMode,
  DateTimeFooterPlaceholderSpec,
  FooterPlaceholderSpec,
  FooterPlaceholders,
  FormatScheme,
  GradientStop,
  HeaderFooter,
  HexColor,
  ImageBackground,
  ImageBackgroundFit,
  ImageBackgroundPosition,
  LayoutChildReference,
  LayoutLength,
  LayoutPlaceholderSpec,
  LayoutSpacing,
  LayoutStyle,
  LineHeight,
  LinearGradient,
  LinkTarget,
  Locator,
  LocatorResource,
  MasterPlaceholderMap,
  MasterPlaceholderSpec,
  MasterTextStyles,
  MorphKey,
  MorphScope,
  NativeColorSlot,
  ObjectTransform,
  PaddingStyle,
  PlaceholderLevelStyle,
  PlaceholderListStyles,
  PlaceholderMap,
  PlaceholderOrient,
  PlaceholderSize,
  PlaceholderStyle,
  PreviewError,
  PreviewPlaceholder,
  PreviewTransform,
  RadialGradient,
  Rect,
  Resolution,
  ResolutionDimensionsSummary,
  ResolutionReport,
  ResolvedComment,
  ResolvedFooter,
  ResolvedFooterSlot,
  ResolvedImage,
  ResolvedVideo,
  ResolvedAudio,
  ResolvedLayout,
  ResolvedMaster,
  ResolvedObject,
  ResolvedPlaceholder,
  ResolvedResource,
  ResolvedSlide,
  ResolvedSlideLayout,
  ResolvedTable,
  ResolvedTableCell,
  ResolvedTableRow,
  ResolveOptions,
  ResourceSource,
  RichTextItem,
  SchemeColorName,
  SchemeColorSlot,
  ScreenPoint,
  SectionProps,
  Shadow,
  SlideBackground,
  SlideDateTimeValue,
  SlideFooterValue,
  SlideNumberValue,
  SlideLayoutType,
  SlideLocator,
  StyleUpdate,
  Target,
  TargetName,
  TextMetrics,
  TextPlaceholderRole,
  Theme,
  ThemeColor,
  ThemeData,
  ThemeFontSlot,
  ThemeInput,
  ThemeOverride,
  ThemeShade,
  UnmeasuredFontIssue,
  VisualStyle,
} from "@pptxdk/core/kernel";
export type {
  DeckProps,
  SlideLayoutDefinition,
  SlideLayoutProps,
  SlideMasterProps,
  SlideProps,
} from "@pptxdk/core/document";
export { defineSlideLayout } from "@pptxdk/core/document";
export { boxCapability } from "@pptxdk/core/capabilities/box";
export { chartCapability } from "@pptxdk/core/capabilities/chart";
export type {
  ChartAxis,
  ChartAxisCrossing,
  ChartAxisPosition,
  ChartAxisReferences,
  ChartCategoryAxis,
  ChartCategoryAxisReferences,
  ChartCustomErrorBars,
  ChartDataLabelOverride,
  ChartDataLabels,
  ChartDisplayBlanksAs,
  ChartErrorBarInclude,
  ChartErrorBars,
  ChartErrorBarValues,
  ChartGroup,
  ChartGroupData,
  ChartKind,
  ChartLine,
  ChartLineDash,
  ChartMarker,
  ChartMarkerSymbol,
  ChartPoint,
  ChartSeries,
  ChartSeriesDataLabelOverride,
  ChartTickLabelPosition,
  ChartTickMark,
  ChartTitle,
  ChartTrendline,
  ChartTrendlineType,
  ChartValueAxis,
  ChartXYAxisReferences,
  ColumnOrBarChartGroup,
  DoughnutChartGroup,
  IndependentCategoryData,
  IndependentCategorySeries,
  LineOrAreaChartGroup,
  PieChartGroup,
  ScatterChartGroup,
  ScatterChartPoint,
  ScatterChartSeries,
  ScatterData,
  ScatterDataLabelOverride,
  ScatterDataLabels,
  ScatterErrorBars,
  ScatterLine,
  SharedCategoryData,
} from "@pptxdk/core/capabilities/chart";
export { footerPlaceholderCapability } from "@pptxdk/core/capabilities/footer-placeholder";
export { groupCapability } from "@pptxdk/core/capabilities/group";
export { imageCapability } from "@pptxdk/core/capabilities/image";
export type {
  ImageSource,
  ImageVisualStyle,
} from "@pptxdk/core/capabilities/image";
export { lineCapability } from "@pptxdk/core/capabilities/line";
export type {
  LineAdjust,
  LineEndpoint,
  LineLayoutStyle,
  LinePort,
  LineRouting,
  LineStroke,
  LineStrokeValue,
  LineStyle,
  LineVisualStyle,
} from "@pptxdk/core/capabilities/line";
export { mastersCapability } from "@pptxdk/core/capabilities/masters";
export { placeholderCapability } from "@pptxdk/core/capabilities/placeholder";
export type {
  PlaceholderDeclarationProps,
  PlaceholderNode,
} from "@pptxdk/core/capabilities/placeholder";
export {
  after,
  appear,
  breathe,
  collapse,
  createMotionScopeHandle,
  disappear,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
  motionCapability,
  motionSchedule,
  onStep,
  repeat,
  spin,
  spinIn,
  spinOut,
  spinOptionsSchema,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "@pptxdk/core/capabilities/motion";
export type {
  BreatheEffect,
  BreatheOptions,
  Easing,
  Effect,
  EffectInstance,
  EffectOptions,
  EffectPreset,
  EmphasisEffect,
  EmphasisEffectDeclaration,
  EntranceEffect,
  EntranceEffectDeclaration,
  ExitEffect,
  ExitEffectDeclaration,
  ExitPreset,
  FillColorOptions,
  InstantEffectOptions,
  MotionCompletionState,
  MotionCue,
  MotionCueRef,
  MotionDecision,
  MotionDependency,
  MotionDifference,
  MotionDirection,
  MotionEffectRef,
  MotionGranularity,
  MotionIntervalRef,
  MotionMembership,
  MotionMoment,
  MotionMomentOffset,
  MotionMomentRef,
  MotionNativeProjection,
  MotionSchedule,
  MotionScopeHandle,
  MotionScopeMode,
  MotionScopeQueryMember,
  MotionScopeRef,
  MotionScopeSchedule,
  MotionStartDependency,
  MotionStepQuery,
  MotionStepRef,
  MotionTargetRange,
  MotionTime,
  MotionTiming,
  RepeatCount,
  RepeatedEffect,
  ResolvedMotionEffect,
  ResolvedMotionMoment,
  ResolvedMotionScope,
  ResolvedMotionStep,
  SpinOptions,
  SteppedEffect,
} from "@pptxdk/core/capabilities/motion";
export { commentCapability } from "@pptxdk/core/capabilities/comment";
export type { CommentAuthorProps } from "@pptxdk/core/document";
export { notesCapability } from "@pptxdk/core/capabilities/notes";
export type { NotesDeclarationProps } from "@pptxdk/core/document";
export {
  blockArc,
  linearGradient,
  path,
  preset,
  radialGradient,
  shapeCapability,
} from "@pptxdk/core/capabilities/shape";
export type {
  CustomGeometry,
  Geometry,
  GeometryPath,
  PathCommand,
  PathOptions,
  PresetGeometry,
  PresetGeometryName,
} from "@pptxdk/core/capabilities/shape";
export { tableCapability } from "@pptxdk/core/capabilities/table";
export type {
  TableCellStyle,
  TableColumn,
  TableRowStyle,
  TableSpacing,
  TableStyle,
  TableTextStyle,
  TableVerticalAlign,
} from "@pptxdk/core/capabilities/table";
export {
  font,
  fromFontCollection,
  textCapability,
} from "@pptxdk/core/capabilities/text";
export type {
  ParagraphStyle,
  RunTextStyle,
  ShapeTextStyle,
  TextAlignment,
  TextList,
  TextStyle,
  TextFillValue,
} from "@pptxdk/core/capabilities/text";
export {
  transitionCapability,
  transitions,
} from "@pptxdk/core/capabilities/transition";
export type {
  FlipTransition,
  MorphTransition,
  StandardTransition,
  StripsDirection,
  Transition,
  TransitionDirection,
  TransitionDuration,
  TransitionSpeed,
} from "@pptxdk/core/capabilities/transition";

export { isSlideLayoutDefinition } from "@pptxdk/core/document";

export {
  videoCapability,
  type VideoSource,
  type MediaPlaybackProps,
  type MediaTrim,
} from "@pptxdk/core/capabilities/video";

export {
  audioCapability,
  type AudioSource,
} from "@pptxdk/core/capabilities/audio";

export type { DateTimeFormat } from "@pptxdk/core/document";
export type {
  PrintDateTimeValue,
  PrintHeaderFooter,
} from "@pptxdk/core/document";
