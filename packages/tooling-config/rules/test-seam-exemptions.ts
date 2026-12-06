import type { TestSeamExemption } from "./verification-files.ts";

const fontParsing =
  "Font table parsing, HarfBuzz shaping, subsetting, or system font discovery is pure logic whose end-to-end verification through capability scenarios would be disproportionate.";

const algorithmicKernel =
  "High-branch text shaping, script segmentation, or WebAssembly subsetting is pure algorithmic kernel logic with no PPTX production.";

/**
 * Test modules allowed to import non-exported package entry points. Every entry states which
 * self-contained deep-module category justifies the bypass, plus why the capability scenario layer
 * is not the right seam. Missing files, empty reasons, or unknown categories fail the rule, so
 * deleted modules cannot leave silent exceptions behind.
 */
export const testSeamExemptions: readonly TestSeamExemption[] = [
  {
    file: "packages/core/src/capabilities/font/test/font-unit.test.ts",
    category: "binary-codec",
    reason: fontParsing,
  },
  {
    file: "packages/core/test/pure-web-primitives.test.ts",
    category: "binary-codec",
    reason:
      "Pure web primitives such as SHA-256, OPC paths, WASM cancellation, SFNT names, audio metadata, and EOT parsing are internal functions with no PPTX production.",
  },
  {
    file: "packages/preview/test/png-codec.test.ts",
    category: "binary-codec",
    reason:
      "PNG codec behavior is internal pure logic; the preview capability seam only exposes rendered output.",
  },
  {
    file: "packages/core/src/capabilities/shared/test/text-dual-script.test.ts",
    category: "algorithmic-kernel",
    reason: algorithmicKernel,
  },
  {
    file: "packages/core/test/harfbuzz-prewarm-resolve.test.ts",
    category: "algorithmic-kernel",
    reason: algorithmicKernel,
  },
  {
    file: "packages/core/test/harfbuzz-subset-wasm.test.ts",
    category: "algorithmic-kernel",
    reason: algorithmicKernel,
  },
  {
    file: "packages/pptxdk/test/macos-system-fonts.test.ts",
    category: "foreign-os-adapter",
    reason: fontParsing,
  },
  {
    file: "packages/pptxdk/test/windows-system-fonts.test.ts",
    category: "foreign-os-adapter",
    reason: fontParsing,
  },
  {
    file: "packages/tooling-config/test/architecture-rules.test.ts",
    category: "tooling-rule",
    reason:
      "Tooling rule self-test: exercises verule rules against temporary fixtures and never imports the SDK or produces PPTX.",
  },
];
