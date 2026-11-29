export { readAlternateContent } from "#/kernel/pptx-read/alternate-content.ts";
export type { AlternateContentSelection } from "#/kernel/pptx-read/alternate-content.ts";
export {
  arrowTypeSchema,
  arrowTypes,
  readBlipFill,
  readDrawingColor,
  readEffectList,
  readGradientFill,
  readLineBorder,
  readRunFillAndStroke,
  readTextStroke,
  readPlaceholderSpPrVisuals,
  readPlaceholderTransform,
  readTransformXml,
} from "#/kernel/pptx-read/visual.ts";
export type {
  ArrowType,
  ImportedLineBorder,
  ImportedTransform,
  PlaceholderSpPrVisualOptions,
} from "#/kernel/pptx-read/visual.ts";
export {
  ImportError,
  cascadedOmissionSchema,
  editabilityLossSchema,
  fatalImportIssueSchema,
  importDiagnosticSchema,
  importLocationSchema,
  importOptionsSchema,
  importReportSchema,
} from "#/kernel/pptx-read/diagnostics.ts";
export type {
  CascadedOmission,
  EditabilityLoss,
  FatalImportIssue,
  ImportDiagnostic,
  ImportLocation,
  ImportOptions,
  ImportReport,
  UnconsumedXmlItem,
} from "#/kernel/pptx-read/diagnostics.ts";
export {
  allocateScopedAuthorId,
  appendUnconsumedDiagnostics,
  consumeIdentityShapeTreeBoilerplate,
} from "#/kernel/pptx-read/shape-tree.ts";
export {
  isNonDefaultColorMap,
  readColorMapElement,
  readColorMapOverride,
  readThemeOverridePart,
  readThemePart,
} from "#/kernel/pptx-read/themes.ts";
export {
  readEmbeddedFontList,
  readPresentationThemeFontScheme,
  readRunFontSlots,
  unpackEotFontData,
} from "#/kernel/pptx-read/fonts.ts";
export type {
  EmbeddedFontRecord,
  EmbeddedFontSlot,
  EmbeddedFontSlotRecord,
  PresentationFontSchemeInfo,
  UnpackedEotResult,
} from "#/kernel/pptx-read/fonts.ts";
export {
  defineCanvasMechanism,
  defineShowMechanism,
} from "#/kernel/pptx-read/mechanism.ts";
export type {
  BoxCoordinateMapper,
  DeckImportContext,
  DeckImportHandler,
  DeckImportOutcome,
  DeferredSlideLink,
  ImportedPlaceholderSpPr,
  ImportMechanismHandler,
  OmittedSlideObjectInfo,
  PlaceholderVisualReader,
  ScopeConnectorResolutionContext,
  ShapeTreeImportContext,
  ShapeTreeImportHandler,
  ShapeTreeImportOutcome,
  SlideImportContext,
  SlideImportHandler,
  PrintMasterReader,
  SlideImportOutcome,
  TextInlineImportContext,
  TextInlineImportHandler,
} from "#/kernel/pptx-read/mechanism.ts";
export {
  A_NS,
  CHART_NS,
  CONTENT_TYPES_NS,
  C_NS,
  DIAGRAM_NS,
  DSP_NS,
  EMU_PER_PX,
  MC_NS,
  OPC_REL_NS,
  P14_CREATION_ID_EXT_URI,
  P14_NS,
  P14_SECTION_LIST_EXT_URI,
  P159_NS,
  P_NS,
  REL_CHART,
  REL_DIAGRAM_COLORS,
  REL_DIAGRAM_DATA,
  REL_DIAGRAM_DRAWING,
  REL_DIAGRAM_LAYOUT,
  REL_DIAGRAM_QUICK_STYLE,
  REL_FONT,
  REL_HANDOUT_MASTER,
  REL_HYPERLINK,
  REL_IMAGE,
  REL_NOTES_MASTER,
  REL_NOTES_SLIDE,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
  REL_SLIDE_LAYOUT,
  REL_SLIDE_MASTER,
  REL_THEME,
  REL_THEME_OVERRIDE,
  R_NS,
  STRICT_NS_PREFIX,
  STRICT_P_NS,
  STRICT_REL_OFFICE_DOCUMENT,
  TABLE_NS_URI,
  XMLNS_NS,
  XML_NS,
  canonicalQName,
  emuToPx,
} from "#/kernel/pptx-read/namespaces.ts";
export {
  opcRelationshipSchema,
  openPptxPackage,
  parseRelationshipsXml,
  relsPathFor,
  resolvePartPath,
} from "#/kernel/pptx-read/opc.ts";
export type {
  OpcRelationship,
  ParsedRelationshipEntry,
  PptxPackage,
} from "#/kernel/pptx-read/opc.ts";
export {
  buildRelationshipIndex,
  inspectUnsupportedGraphicFrame,
  peekShapeTreeObjectIdentity,
  resolveExternalRelationshipTarget,
  resolveInternalRelationshipTarget,
} from "#/kernel/pptx-read/resources.ts";
export type {
  RelationshipIndex,
  ResolvedExternalResource,
  ResolvedInternalResource,
} from "#/kernel/pptx-read/resources.ts";
export {
  MAXIMUM_COORDINATE_PX,
  MAXIMUM_LINE_WIDTH_EMU,
  MAXIMUM_WRITABLE_EMU,
  extentEmuFragmentSchema,
  hexRgb6Schema,
  nonNegativeExtentEmuFragmentSchema,
  normalizeBulletCharacter,
  offsetEmuFragmentSchema,
  ooxmlAutoNumStartAtSchema,
  ooxmlBaselineShiftThousandthsSchema,
  ooxmlBoolSchema,
  ooxmlFontSizeCentipointsSchema,
  ooxmlIntSchema,
  ooxmlKerningCentipointsSchema,
  ooxmlLetterSpacingCentipointsSchema,
  ooxmlLineSpacingPercentSchema,
  ooxmlLineSpacingPointsSchema,
  ooxmlLineWidthEmuSchema,
  ooxmlListLevelSchema,
  ooxmlNonNegativeIntSchema,
  ooxmlPlaceholderRoleSchema,
  ooxmlParagraphSpacingPointsSchema,
  ooxmlPositiveIntSchema,
  ooxmlPositiveLineWidthEmuSchema,
  ooxmlWritableExtentEmuSchema,
  ooxmlWritableInt32CoordEmuSchema,
  ooxmlWritablePositiveExtentEmuSchema,
  readOoxmlBoxInsets,
  readOoxmlRunAttrStyles,
  transformAttributesFragmentSchema,
} from "#/kernel/pptx-read/xml-fragments.ts";
export type {
  ExtentEmuFragment,
  NonNegativeExtentEmuFragment,
  OffsetEmuFragment,
  OoxmlBoxInsetsResult,
  OoxmlRunAttrStyleResult,
  TransformAttributesFragment,
} from "#/kernel/pptx-read/xml-fragments.ts";
export {
  XmlElementCursor,
  parseXmlPart,
} from "#/kernel/pptx-read/xml-reader.ts";

export {
  mediaPictureKind,
  type ImportedMediaTiming,
} from "#/kernel/pptx-read/media.ts";
