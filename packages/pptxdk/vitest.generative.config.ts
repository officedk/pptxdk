import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { sdkTest } from "./vitest.config.ts";

// Run the generative gate against the built package only: no `conditions: source` and no
// source-tree aliases, so every oracle result extrapolates to the published artifact.
export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    ...sdkTest,
    include: ["test/generative/**/*.test.ts"],
    exclude: ["**/node_modules/**", "**/dist/**"],
    maxWorkers: 1,
    // Hosted Azure runners can take over 4 minutes on the full t=2 matrix and coverage certifier.
    testTimeout: 600_000,
    hookTimeout: 600_000,
  },
});
