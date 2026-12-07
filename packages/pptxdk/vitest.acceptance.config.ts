import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { sdkTest } from "./vitest.config.ts";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    ...sdkTest,
    include: ["test/acceptance/**/*.test.{ts,tsx}"],
    exclude: ["**/node_modules/**", "**/dist/**"],
    maxWorkers: 4,
    // Allow multi-scenario builds and .NET validation on slower hosted runners.
    testTimeout: 60_000,
  },
});
