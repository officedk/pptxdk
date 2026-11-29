export { emit, emittedBuildQuery, validateOptions } from "#/emit/emit.ts";
export { pptxParts } from "./ooxml.ts";
export {
  assertXml10Characters,
  colorMapAttributesXml,
  colorMapOverrideXml,
  layoutXml,
  masterXml,
  placeholderRefXml,
  pxToEmu,
  resolvedColorXml,
  sectionListXml,
  themeOverrideXml,
  themeXml,
  xmlDocument,
  xmlEscape,
} from "#/kernel/pptx-write/xml.ts";
export type {
  EmittedSlideLayoutSpec,
  EmittedSlideMasterSpec,
  MastersEmitDriver,
  PptxPackagePart,
  PptxPackageRelationshipSet,
  PptxPackageResource,
  PptxRelationship,
} from "#/emit/ooxml.ts";
export {
  buildDiagnosticSchema,
  buildOptionsSchema,
  emitOptionsSchema,
  extensionSchema,
  fontEmbeddingModeSchema,
  formatBaseline,
  formatBaselineSchema,
  targetNameSchema,
  targetSchema,
  targets,
} from "#/kernel/build.ts";
export type {
  BuildDiagnostic,
  BuildOptions,
  BuildReport,
  BuildResult,
  EmitOptions,
  EmitResult,
  Extension,
  FontEmbeddingMode,
  Resolution,
  Target,
  TargetName,
} from "#/kernel/build.ts";
