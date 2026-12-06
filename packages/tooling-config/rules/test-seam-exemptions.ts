import type { VerificationExemption } from "./verification-files.ts";

const fontParsing =
  "Font table parsing, HarfBuzz shaping, subsetting, or system font discovery is pure logic whose end-to-end verification through capability scenarios would be disproportionate.";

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
    file: "packages/core/test/harfbuzz-prewarm-resolve.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/core/test/harfbuzz-subset-wasm.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/core/test/pure-web-primitives.test.ts",
    reason:
      "Pure web primitives such as SHA-256, OPC paths, WASM cancellation, SFNT names, audio metadata, and EOT parsing are internal functions with no PPTX production.",
  },
  {
    file: "packages/preview/test/png-codec.test.ts",
    reason:
      "PNG codec behavior is internal pure logic; the preview capability seam only exposes rendered output.",
  },
  {
    file: "packages/pptxdk/test/macos-system-fonts.test.ts",
    reason: fontParsing,
  },
  {
    file: "packages/pptxdk/test/windows-system-fonts.test.ts",
    reason: fontParsing,
  },
  // Task 08 will let `examples/*` tests import their own application source; until the rule
  // recognizes that consumer role these two whole-deck example tests stay explicitly exempt.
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
