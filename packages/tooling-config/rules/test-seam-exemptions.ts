import type { VerificationExemption } from "./verification-files.ts";

const fontParsing =
  "Font table parsing, HarfBuzz shaping, subsetting, or system font discovery is pure logic whose end-to-end verification through capability scenarios would be disproportionate.";
const schemaLogic =
  "Author or theme Zod schemas, schema diagnostics, and unit conversions are pure logic with no PPTX production; they need direct schema-level cases.";
const codegenLogic =
  "Codegen printing and diagnostic paths are pure logic; capability scenarios batch-compile generated source but cannot enumerate printer branches directly.";
const importLogic =
  "OPC and XML read primitives, malformed-input recovery, and import diagnostics are internal parsing logic exercised at file level; external fixtures cover the end-to-end path.";
const cliLogic =
  "CLI commands are not a package export; CLI flags, exit codes, and error mapping are verified through the CLI runner module itself.";

/**
 * Test modules allowed to import non-exported package entry points. Every entry names the pure
 * logic or private application surface that cannot be tested through a package export, plus the
 * reason the capability scenario layer is not the right seam. Missing files or empty reasons fail
 * the rule, so deleted modules cannot leave silent exceptions behind.
 */
export const testSeamExemptions: readonly VerificationExemption[] = [
  {
    file: "packages/core/src/capabilities/font/test/font-unit.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/core/src/capabilities/shared/test/text-dual-script.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/core/src/capabilities/footer-placeholder/test/footer-placeholder-unit.test.ts",
    reason: `${schemaLogic} Print header/footer schemas and codegen error paths are checked here.`,
  },
  {
    file: "packages/core/src/capabilities/masters/test/masters-codegen.test.ts",
    reason: `${codegenLogic} Master and layout paragraph EMU ranges have no public export.`,
  },
  {
    file: "packages/core/src/capabilities/text/test/text-codegen.test.ts",
    reason: `${codegenLogic} Text, paragraph, and span style error matrices have no public export.`,
  },
  {
    file: "packages/core/src/capabilities/transition/test/transition-codegen.test.ts",
    reason: `${codegenLogic} Transition printer branches have no public export.`,
  },
  {
    file: "packages/core/test/author-schemas.test.ts",
    reason: `${schemaLogic} Author schema roots and their diagnostics are not exported individually.`,
  },
  {
    file: "packages/core/test/theme-schemas.test.ts",
    reason: `${schemaLogic} Theme schema parsing and inheritance have no public direct seam.`,
  },
  {
    file: "packages/core/test/document-schemas.test.ts",
    reason: `${schemaLogic} Document and capability schema validation paths have no public direct seam.`,
  },
  {
    file: "packages/core/test/codegen/codegen.test.ts",
    reason: `${codegenLogic} The printer and emitted-source matrix are internal modules.`,
  },
  {
    file: "packages/core/test/harfbuzz-prewarm-resolve.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/core/test/harfbuzz-subset-wasm.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/core/test/import/connector-primitives.test.ts",
    reason: `${importLogic} Connector import primitives have no public export.`,
  },
  {
    file: "packages/core/test/import/fonts.test.ts",
    reason: `${importLogic} Font part recovery and theme font import have no public export.`,
  },
  {
    file: "packages/core/test/import/import.test.ts",
    reason: `${importLogic} Malformed-part recovery and import diagnostics are internal.`,
  },
  {
    file: "packages/core/test/import/masters.test.ts",
    reason: `${importLogic} Master and layout import parsing is internal.`,
  },
  {
    file: "packages/core/test/import/recovery.test.ts",
    reason: `${importLogic} Recovery diagnostics and malformed XML boundaries are internal.`,
  },
  {
    file: "packages/core/test/import/sections-notes.test.ts",
    reason: `${importLogic} Section and notes import parsing is internal.`,
  },
  {
    file: "packages/core/test/import/test-masters-cap.ts",
    reason: `${importLogic} Shared import test capability support has no public export.`,
  },
  {
    file: "packages/core/test/import/themes.test.ts",
    reason: `${importLogic} Theme import and color-map parsing are internal.`,
  },
  {
    file: "packages/core/test/production-closure.test.ts",
    reason:
      "Production closure checks public subpaths and the internal resolver/codegen boundary; capability scenarios cannot observe which modules a subpath loads.",
  },
  {
    file: "packages/core/test/pure-web-primitives.test.ts",
    reason:
      "Pure web primitives such as SHA-256, OPC paths, WASM cancellation, SFNT names, audio metadata, and EOT parsing are internal functions with no PPTX production.",
  },
  {
    file: "packages/core/test/scope-target-and-layout.test.ts",
    reason:
      "Resolver scope and layout contracts are pure resolution logic; capability scenarios cover their written output but not every branch of the internal contract.",
  },
  {
    file: "packages/preview/test/png-codec.test.ts",
    reason:
      "PNG codec behavior is internal pure logic; the preview capability seam only exposes rendered output.",
  },
  {
    file: "packages/preview/test/preview.test.ts",
    reason:
      "Internal preview raster and codec paths need direct cases; public preview output is covered by capability scenarios.",
  },
  {
    file: "packages/pptxdk/test/cli/cli.test.ts",
    reason: cliLogic,
  },
  {
    file: "packages/pptxdk/test/cli/scenarios.test.ts",
    reason: cliLogic,
  },
  {
    file: "packages/pptxdk/test/cli/codegen-error.test.ts",
    reason: cliLogic,
  },
  {
    file: "packages/pptxdk/test/macos-system-fonts.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/pptxdk/test/windows-system-fonts.test.ts",
    reason: fontParsing,
  },
  {
    file: "examples/aether-link/test/aether-link.test.tsx",
    reason:
      "Whole-deck example acceptance imports the private application modules of the example; the example publishes only the composed deck.",
  },
  {
    file: "examples/deepseek-systems/test/deepseek-systems.test.tsx",
    reason:
      "Whole-deck example acceptance imports the private application modules of the example; the example publishes only the composed deck.",
  },
];
