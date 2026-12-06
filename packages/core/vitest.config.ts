import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

export default defineConfig({
  ...shared,
  // These self-contained kernels resolve package-internal `#/*` modules and need no build output.
  resolve: { conditions: ["source"] },
  ssr: { resolve: { conditions: ["source"] } },
  test: {
    ...shared.test,
    include: [
      "src/capabilities/font/test/font-unit.test.ts",
      "src/capabilities/shared/test/text-dual-script.test.ts",
      "test/harfbuzz-prewarm-resolve.test.ts",
      "test/harfbuzz-subset-wasm.test.ts",
      "test/pure-web-primitives.test.ts",
    ],
    maxWorkers: 4,
    testTimeout: 15_000,
  },
});
