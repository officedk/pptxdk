import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { sdkTest } from "./vitest.config.ts";

export default defineConfig({
  ...shared,
  // The discrete-value harness still reads the internal author-schema root registry. Its sealed
  // font handles only match schemas from the same source graph, so keep source resolution here
  // until task 06 replaces the registry with public-type extraction.
  resolve: { conditions: ["source"] },
  ssr: { resolve: { conditions: ["source"] } },
  test: {
    ...shared.test,
    ...sdkTest,
    include: ["test/schema-value-coverage/**/*.test.ts"],
    maxWorkers: 1,
    testTimeout: 60_000,
  },
});
