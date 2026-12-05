export const lightTestFiles = [
  "src/capabilities/font/test/font-unit.test.ts",
  "src/capabilities/footer-placeholder/test/footer-placeholder-unit.test.ts",
  "src/capabilities/line/test/line-schemas.test.ts",
  "src/capabilities/masters/test/masters-codegen.test.ts",
  "src/capabilities/motion/test/motion-schemas.test.ts",
  "src/capabilities/text/test/text-codegen.test.ts",
  "src/capabilities/transition/test/transition-codegen.test.ts",
  "test/author-schemas.test.ts",
  "test/codegen/codegen.test.ts",
  "test/document-schemas.test.ts",
  "test/harfbuzz-prewarm-resolve.test.ts",
  "test/harfbuzz-subset-wasm.test.ts",
  "test/import/connector-primitives.test.ts",
  "test/import/fonts.test.ts",
  "test/import/import.test.ts",
  "test/import/masters.test.ts",
  "test/import/recovery.test.ts",
  "test/import/sections-notes.test.ts",
  "test/import/themes.test.ts",
  "test/pure-web-primitives.test.ts",
  "test/scope-target-and-layout.test.ts",
  "test/theme-schemas.test.ts",
] as const;

export const heavyTestFiles = [
  "src/capabilities/shared/test/text-dual-script.test.ts",
  "test/production-closure.test.ts",
] as const;
