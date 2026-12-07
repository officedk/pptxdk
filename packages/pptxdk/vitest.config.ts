import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

// Run every suite against the built package and let native Node own its ESM instances so eager
// imports, dynamic `import()` and synchronous codegen share one set of core classes and WeakMaps.
export const sdkTest = {
  server: {
    deps: {
      external: [/^@officedk\/pptxdk(?:\/|$)/u, /\/packages\/pptxdk\/dist\//u],
    },
  },
};

export default defineConfig({
  test: {
    // CLI subprocesses and deck rebuilds share CPU with the other workspace suites.
    maxWorkers: 4,
    // Allow cold font, WASM, PPTX validation, and CLI subprocess tests on slower hosted runners.
    testTimeout: 60_000,
    projects: [
      {
        ...shared,
        test: {
          ...shared.test,
          ...sdkTest,
          name: "development",
          exclude: [
            "**/node_modules/**",
            "**/dist/**",
            "test/acceptance/**",
            "test/browser/**",
            "test/schema-value-coverage/**",
            "test/public-type-extractor/**",
            "test/generative/**",
          ],
        },
      },
      // React adaptation reads private reconciler state; ADR-0018 requires real integration acceptance against the production build users run.
      {
        ...shared,
        test: {
          ...shared.test,
          ...sdkTest,
          name: "production",
          include: ["test/async-build.test.tsx"],
          env: { NODE_ENV: "production" },
        },
      },
    ],
  },
});
