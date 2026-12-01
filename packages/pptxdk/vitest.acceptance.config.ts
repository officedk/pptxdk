import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { sdkTest } from "./vitest.config.ts";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    ...sdkTest,
    include: ["test/acceptance/**/*.test.{ts,tsx}"],
    maxWorkers: 4,
    testTimeout: 15_000,
  },
});
