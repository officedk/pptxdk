export { createCodegen } from "#/codegen/codegen.ts";
export { isReservedCodegenIdentifier } from "#/codegen/identifiers.ts";
export {
  CodegenError,
  codegenDiagnosticCodeSchema,
  codegenDiagnosticSchema,
  codegenOptionsSchema,
  codegenRuntimeSchema,
  codegenTargetSchema,
  defineObjectCodegen,
  defineSlideCodegen,
  expr,
} from "#/kernel/codegen.ts";
export type {
  CodegenContext,
  CodegenContribution,
  CodegenDiagnostic,
  CodegenDiagnosticCode,
  CodegenEntryName,
  CodegenExpr,
  CodegenFileContent,
  CodegenOptions,
  CodegenPropSerializer,
  CodegenResult,
  CodegenRuntime,
  CodegenTarget,
  CodegenValueSerializer,
  DeclarationCodegenHandler,
  ObjectCodegenContribution,
  ProductionDeclarationKind,
  SlideCodegenContribution,
} from "#/kernel/codegen.ts";
