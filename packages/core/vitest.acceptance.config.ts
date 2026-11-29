import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { heavyTestFiles } from "./test/test-files.ts";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    include: [...heavyTestFiles],
    maxWorkers: 4,
    testTimeout: 15_000,
  },
});
