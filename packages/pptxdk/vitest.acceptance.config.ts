import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { sdkTest } from "./vitest.config.ts";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    ...sdkTest,
    include: ["test/acceptance/**/*.test.{ts,tsx}"],
    // Artifact export is an on-demand task; it needs an external output directory.
    exclude: [
      "**/node_modules/**",
      "**/dist/**",
      "test/acceptance/artifacts/**",
    ],
    maxWorkers: 4,
    testTimeout: 15_000,
  },
});
