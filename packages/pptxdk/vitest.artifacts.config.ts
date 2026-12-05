import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { sdkTest } from "./vitest.config.ts";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    ...sdkTest,
    include: ["test/acceptance/artifacts/**/*.test.ts"],
    maxWorkers: 1,
    testTimeout: 15 * 60_000,
  },
});
